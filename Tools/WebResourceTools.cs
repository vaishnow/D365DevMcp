using System.ComponentModel;
using System.Text.RegularExpressions;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using ModelContextProtocol.Server;
using static D365DevMcp.ToolJson;

namespace D365DevMcp.Tools;

[McpServerToolType]
public static class WebResourceTools
{
    private const string LibraryPrefix = "$webresource:";
    private const int MaxLineLength = 400;
    private const int MaxHits = 10;

    // webresourcetype: HTML, CSS, JScript, XML, XSL, SVG, RESX. The others are images and Silverlight.
    private static readonly HashSet<int> TextTypes = [1, 2, 3, 4, 9, 11, 12];

    [McpServerTool(Name = "d365_get_web_resource", ReadOnly = true), Description("Read a text web resource (JavaScript, HTML, CSS, XML, RESX, SVG) as plain text, or only the part you need. With 'find', returns the function's definition first, then the other matching lines; pass a ribbon rule's Library as 'name' and its FunctionName as 'find' to see what the rule checks. Without 'find', returns a window of lines, each cut at 400 characters. With 'compareFile', tells whether a local file is the same as the deployed one, and if not, shows the deployed part that differs and the matching line range of the local file (read those lines yourself). Published content only: saved but unpublished changes are not included.")]
    public static string GetWebResource(
        [Description("Web resource name, e.g. 'md_/scripts/common.js'. A '$webresource:' prefix is accepted.")] string name,
        [Description("Optional function name or text to find (case-insensitive), e.g. 'CommonFunctions.isLeasingApp'.")] string? find = null,
        [Description("First line to return when 'find' is not given. Default 1.")] int startLine = 1,
        [Description("Maximum lines to return, per definition when 'find' is given (1-500); raise it when a definition is marked truncated. Default 60.")] int maxLines = 60,
        [Description("Optional environment name (see d365_list_environments) to read from instead of the session's active one. Does not switch the session.")] string? environment = null,
        [Description("Optional full path of a local file to compare with, e.g. 'D:\\repo\\scripts\\common.js'. Line endings, byte order mark and blank lines at the end are ignored. Not together with 'find'.")] string? compareFile = null)
    {
        name = name.Trim();
        if (name.StartsWith(LibraryPrefix, StringComparison.OrdinalIgnoreCase))
        {
            name = name[LibraryPrefix.Length..];
        }
        if (name.Length == 0)
        {
            throw new ArgumentException("name is required, e.g. 'md_/scripts/common.js'.");
        }
        maxLines = Math.Clamp(maxLines, 1, 500);
        string[]? local = null;
        if (!string.IsNullOrWhiteSpace(compareFile))
        {
            if (!string.IsNullOrWhiteSpace(find))
            {
                throw new ArgumentException("Pass either find or compareFile, not both.");
            }
            using var file = new StreamReader(CheckLocalFile(compareFile.Trim()));
            local = Lines(file);
        }

        var (environmentName, client) = DataverseConnection.Resolve(environment);
        var query = new QueryExpression("webresource")
        {
            ColumnSet = new ColumnSet("name", "webresourcetype", "content", "modifiedon"),
            TopCount = 1
        };
        query.Criteria.AddCondition("name", ConditionOperator.Equal, name);
        var record = client.RetrieveMultiple(query).Entities.FirstOrDefault()
            ?? throw new ArgumentException(NotFound(client, name, environmentName));

        var type = record.GetAttributeValue<OptionSetValue>("webresourcetype")?.Value ?? 0;
        if (!TextTypes.Contains(type))
        {
            throw new ArgumentException($"'{name}' is not a text web resource (webresourcetype {type}).");
        }

        using var reader = new StreamReader(new MemoryStream(
            Convert.FromBase64String(record.GetAttributeValue<string>("content") ?? "")));
        var lines = Lines(reader);

        return Json(new
        {
            environment = environmentName,
            name = record.GetAttributeValue<string>("name"),
            modifiedOn = record.GetAttributeValue<DateTime?>("modifiedon"),
            totalLines = lines.Length,
            result = local is not null ? Compare(lines, local, maxLines)
                : string.IsNullOrWhiteSpace(find) ? Window(lines, startLine, maxLines) : Find(lines, find.Trim(), maxLines)
        });
    }

    private static string[] Lines(StreamReader reader) => reader.ReadToEnd().ReplaceLineEndings("\n").Split('\n');

    /// <summary>Drive paths only: opening a network path would send the user's Windows credentials to that server.</summary>
    internal static string CheckLocalFile(string path)
    {
        if (!Path.IsPathFullyQualified(path) || (OperatingSystem.IsWindows() && path[1] != ':'))
        {
            throw new ArgumentException($"compareFile '{path}' must be a full local path such as 'D:\\repo\\common.js', not a relative or network path.");
        }
        return File.Exists(path) ? path : throw new ArgumentException($"compareFile '{path}' does not exist.");
    }

    // shortcut: one range from the first to the last difference, so two far-apart edits show the equal lines between them.
    // Use a real line diff if that gets in the way.
    // The local text is never returned: any file can be named here, and the client has its own, permission-checked file tool.
    internal static object Compare(string[] deployed, string[] local, int maxLines)
    {
        var (deployedEnd, localEnd) = (WithoutBlankEnd(deployed), WithoutBlankEnd(local));
        var first = 0;
        while (first < deployedEnd && first < localEnd && deployed[first] == local[first])
        {
            first++;
        }
        if (first == deployedEnd && first == localEnd)
        {
            return new { equal = true };
        }
        while (deployedEnd > first && localEnd > first && deployed[deployedEnd - 1] == local[localEnd - 1])
        {
            deployedEnd--;
            localEnd--;
        }
        return new
        {
            equal = false,
            note = "Lines before and after these ranges are the same. lineCount 0: the lines exist only on the other side.",
            local = new { startLine = first + 1, lineCount = localEnd - first },
            deployed = new
            {
                startLine = first + 1,
                lineCount = deployedEnd - first,
                truncated = deployedEnd - first > maxLines ? true : (bool?)null,
                text = string.Join("\n", deployed[first..Math.Min(deployedEnd, first + maxLines)].Select((l, i) => Clip(l, FirstDifference(first + i))))
            }
        };

        // Where a long (minified) line starts to differ, so the shown part contains the difference.
        int FirstDifference(int line) => line < local.Length
            ? deployed[line].Zip(local[line]).TakeWhile(c => c.First == c.Second).Count()
            : 0;

        static int WithoutBlankEnd(string[] lines)
        {
            var end = lines.Length;
            while (end > 0 && string.IsNullOrWhiteSpace(lines[end - 1]))
            {
                end--;
            }
            return end;
        }
    }

    internal static object Window(string[] lines, int startLine, int maxLines)
    {
        if (startLine < 1 || startLine > lines.Length)
        {
            throw new ArgumentException($"startLine {startLine} is outside the file (1-{lines.Length}).");
        }
        var end = Math.Min(lines.Length, startLine + maxLines - 1);
        return new { startLine, endLine = end, text = string.Join("\n", lines[(startLine - 1)..end].Select(l => Clip(l, 0))) };
    }

    internal static object Find(string[] lines, string find, int maxLines)
    {
        // A rule names "Namespace.function", but the script usually defines only the last part.
        var isName = Regex.IsMatch(find, @"^[\w$]+(\.[\w$]+)*$");
        var shortName = isName ? find[(find.LastIndexOf('.') + 1)..] : find;

        var definitions = new List<(int Start, int End, bool Truncated, string Text)>();
        if (isName)
        {
            var n = $@"(?<![\w$]){Regex.Escape(shortName)}";
            var definition = new Regex(
                $@"\bfunction\s+{n}\s*\(|{n}\s*[:=]\s*(async\s*)?(function\b|\([^()]*\)\s*=>|[\w$]+\s*=>)|{n}\s*\([^()]*\)\s*\{{",
                RegexOptions.IgnoreCase);
            for (var i = 0; i < lines.Length && definitions.Count < MaxHits; i++)
            {
                if (definition.Match(lines[i]) is { Success: true } match)
                {
                    definitions.Add(Body(lines, i, match.Index, maxLines));
                }
            }
        }

        var others = MatchingLines(find);
        if (others.Count == 0 && definitions.Count == 0 && shortName != find)
        {
            others = MatchingLines(shortName);
        }

        return new
        {
            definitions = definitions.Count == 0
                ? null
                : definitions.Select(d => new { startLine = d.Start, endLine = d.End, truncated = d.Truncated ? true : (bool?)null, text = d.Text }),
            otherMatches = others.Count == 0 ? null : others.Take(MaxHits - definitions.Count),
            otherMatchesTotal = others.Count,
            note = definitions.Count + others.Count == 0 ? $"'{find}' does not occur in this web resource." : null
        };

        List<string> MatchingLines(string text) => lines
            .Select((line, i) => (Line: line, Number: i + 1, At: line.IndexOf(text, StringComparison.OrdinalIgnoreCase)))
            .Where(m => m.At >= 0 && !definitions.Any(d => m.Number >= d.Start && m.Number <= d.End))
            .Select(m => $"{m.Number}: {Clip(m.Line, m.At).Trim()}")
            .ToList();
    }

    // shortcut: counts brackets without skipping strings, comments or regexes, and an arrow function without a semicolon runs
    // on to the next statement; line numbers are returned, so the caller can read on. Use a JavaScript parser if that matters.
    private static (int Start, int End, bool Truncated, string Text) Body(string[] lines, int first, int column, int maxLines)
    {
        var depth = 0;
        var opened = false;
        var last = Math.Min(lines.Length, first + maxLines) - 1;
        var text = new List<string>();
        for (var i = first; i <= last; i++)
        {
            var line = lines[i];
            var isLong = line.Length > MaxLineLength;
            var from = i == first ? column : 0;
            var start = isLong ? Math.Max(0, from - 40) : 0;
            for (var at = from; at < line.Length; at++)
            {
                if (EndsAt(line[at]))
                {
                    text.Add(line[start..(isLong ? at + 1 : line.Length)]);
                    return Result(i, false);
                }
            }
            text.Add(line[start..]);
        }
        return Result(last, last < lines.Length - 1);

        // Until the body opens, brackets belong to the parameters ("opts = {}", "({ id })") or to an arrow function's expression.
        bool EndsAt(char c)
        {
            if (c == '{' && depth == 0)
            {
                opened = true;
            }
            if (c is '{' || (!opened && c is '(' or '['))
            {
                depth++;
            }
            else if (depth > 0 && (c is '}' || (!opened && c is ')' or ']')))
            {
                depth--;
                return opened && depth == 0;
            }
            return !opened && depth == 0 && c is ';' or ',' or '}';
        }

        (int, int, bool, string) Result(int end, bool truncated)
        {
            var joined = string.Join("\n", text);
            var budget = maxLines * MaxLineLength / 2;
            return joined.Length > budget
                ? (first + 1, end + 1, true, joined[..budget])
                : (first + 1, end + 1, truncated, joined);
        }
    }

    /// <summary>Cuts a very long (minified) line around the interesting column.</summary>
    private static string Clip(string line, int column)
    {
        if (line.Length <= MaxLineLength)
        {
            return line;
        }
        var start = Math.Min(Math.Max(0, column - 40), line.Length - MaxLineLength);
        return $"{(start > 0 ? "...[cut] " : "")}{line.Substring(start, MaxLineLength)}{(start + MaxLineLength < line.Length ? " [cut]..." : "")}";
    }

    private static string NotFound(IOrganizationService client, string name, string environmentName)
    {
        var fileName = Path.GetFileNameWithoutExtension(name);
        var query = new QueryExpression("webresource") { ColumnSet = new ColumnSet("name"), TopCount = 10 };
        query.Criteria.AddCondition("name", ConditionOperator.Like, $"%{fileName}%");
        query.AddOrder("name", OrderType.Ascending);
        var close = client.RetrieveMultiple(query).Entities.Select(e => e.GetAttributeValue<string>("name")).ToList();
        return $"Web resource '{name}' not found in {environmentName}."
            + (close.Count > 0 ? $" Similar names: {string.Join(", ", close)}." : "");
    }
}
