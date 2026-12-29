using System.ComponentModel;
using System.Text.RegularExpressions;
using Microsoft.Crm.Sdk.Messages;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using ModelContextProtocol.Server;
using D365DevMcp;
using static D365DevMcp.ToolJson;

namespace D365DevMcp.Tools;

[McpServerToolType]
public static class SolutionTools
{
    [McpServerTool(Name = "d365_list_solutions", ReadOnly = true), Description("List visible solutions with unique name, friendly name (when different), version and isManaged (only when true). Without a filter only unmanaged solutions are listed and managedOmitted counts the rest; with a filter managed ones are included.")]
    public static string ListSolutions(
        [Description("Optional case-insensitive substring of the unique or friendly name.")] string? filter = null,
        [Description("true: unmanaged only; false: all. Default: true without a filter, false with one.")] bool? unmanagedOnly = null,
        [Description("Optional environment name (see d365_list_environments) to read from instead of the session's active one. Does not switch the session.")] string? environment = null)
    {
        var (name, client) = DataverseConnection.Resolve(environment);
        var query = new QueryExpression("solution")
        {
            ColumnSet = new ColumnSet("uniquename", "friendlyname", "version", "ismanaged"),
            Criteria = new FilterExpression()
        };
        query.Criteria.AddCondition("isvisible", ConditionOperator.Equal, true);
        return Json(SolutionList(name, client.RetrieveMultiple(query).Entities, filter, unmanagedOnly));
    }

    internal static object SolutionList(string environment, IEnumerable<Entity> all, string? filter, bool? unmanagedOnly)
    {
        var hasFilter = !string.IsNullOrWhiteSpace(filter);
        var matches = all
            .Select(e => (
                Unique: e.GetAttributeValue<string>("uniquename"),
                Friendly: e.GetAttributeValue<string>("friendlyname"),
                Version: e.GetAttributeValue<string>("version"),
                Managed: e.GetAttributeValue<bool>("ismanaged")))
            .Where(s => !hasFilter
                || (s.Unique?.Contains(filter!, StringComparison.OrdinalIgnoreCase) ?? false)
                || (s.Friendly?.Contains(filter!, StringComparison.OrdinalIgnoreCase) ?? false))
            .OrderBy(s => s.Unique)
            .ToList();
        var shown = unmanagedOnly ?? !hasFilter ? matches.Where(s => !s.Managed).ToList() : matches;

        return new
        {
            environment,
            count = shown.Count,
            managedOmitted = matches.Count > shown.Count ? matches.Count - shown.Count : (int?)null,
            solutions = shown.Select(s => new
            {
                uniqueName = s.Unique,
                friendlyName = s.Friendly == s.Unique ? null : s.Friendly,
                version = s.Version,
                isManaged = s.Managed ? true : (bool?)null
            })
        };
    }

    [McpServerTool(Name = "d365_export_solution", Destructive = false, Idempotent = true), Description("Export a solution as a .zip into the configured export directory (DATAVERSE_EXPORT_DIR; defaults to %LOCALAPPDATA%\\d365-developers-mcp\\exports). Returns the full path written.")]
    public static string ExportSolution(
        [Description("Unique name of the solution to export.")] string uniqueName,
        [Description("Optional bare file name (no directory parts), e.g. 'MySolution.zip'. Defaults to '<uniqueName>.zip'.")] string? fileName = null,
        [Description("Export as managed. Default false (unmanaged).")] bool managed = false)
    {
        var client = DataverseConnection.Current;
        fileName ??= $"{uniqueName}{(managed ? "_managed" : "")}.zip";
        if (string.IsNullOrWhiteSpace(fileName) || fileName != Path.GetFileName(fileName))
        {
            throw new ArgumentException(
                "fileName must be a bare file name without directory parts, e.g. 'MySolution.zip'.");
        }

        var exportDir = ExportDir();

        var resp = (ExportSolutionResponse)client.Execute(new ExportSolutionRequest
        {
            SolutionName = uniqueName,
            Managed = managed
        });

        var path = Path.Combine(exportDir, fileName);
        File.WriteAllBytes(path, resp.ExportSolutionFile);
        return Json(new { exported = true, uniqueName, managed, path, bytes = resp.ExportSolutionFile.Length });
    }

    /// <summary>DATAVERSE_EXPORT_DIR, or %LOCALAPPDATA%\d365-developers-mcp\exports; created if missing.</summary>
    internal static string ExportDir()
    {
        var exportDir = Environment.GetEnvironmentVariable("DATAVERSE_EXPORT_DIR");
        if (string.IsNullOrWhiteSpace(exportDir))
        {
            exportDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "d365-developers-mcp",
                "exports");
        }
        Directory.CreateDirectory(exportDir);
        return exportDir;
    }

    [McpServerTool(Name = "d365_publish", Destructive = false, Idempotent = true), Description("Publish specific tables (entities) by logical name. Preferred way to publish after metadata changes (e.g. d365_create_column) — publishes only what changed. Pass one or more comma-separated table logical names.")]
    public static string Publish(
        [Description("Comma-separated table logical names to publish, e.g. 'account,contact'.")] string tables)
    {
        var client = WriteGuard.Ensure("d365_publish");
        var names = tables.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        if (names.Length == 0)
        {
            throw new ArgumentException("Provide at least one table logical name.");
        }

        foreach (var name in names)
        {
            if (!Regex.IsMatch(name, "^[a-z0-9_]+$"))
            {
                throw new ArgumentException(
                    $"'{name}' is not a valid table logical name (lowercase letters, digits, underscores only).");
            }
        }

        var entitiesXml = string.Concat(names.Select(n => $"<entity>{n}</entity>"));
        client.Execute(new PublishXmlRequest
        {
            ParameterXml = $"<importexportxml><entities>{entitiesXml}</entities></importexportxml>"
        });

        return Json(new { published = true, tables = names });
    }

    [McpServerTool(Name = "d365_publish_all", Destructive = false, Idempotent = true), Description("Publish ALL customizations in the environment. Heavier fallback — prefer d365_publish to publish only the tables you changed.")]
    public static string PublishAll()
    {
        var client = WriteGuard.Ensure("d365_publish_all");
        client.Execute(new PublishAllXmlRequest());
        return Json(new { published = true });
    }
}
