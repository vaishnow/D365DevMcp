using System.ComponentModel;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Microsoft.Crm.Sdk.Messages;
using ModelContextProtocol.Server;
using static D365DevMcp.ToolJson;

namespace D365DevMcp.Tools;

[McpServerToolType]
public static class RibbonTools
{
    [McpServerTool(Name = "d365_ribbon", Destructive = false, Idempotent = true), Description(
        "Explain which rules show, hide or enable a classic ribbon button, and what it runs. Returns each button's command, location, enable and display rules with their checks, and actions, resolved from the complete merged ribbon (out-of-box + custom). Without 'button': only customised buttons. fullXml=true instead writes the full pretty-printed XML (about 600 KB per table) under the export directory (DATAVERSE_EXPORT_DIR, default %LOCALAPPDATA%\\d365-developers-mcp\\exports) in ribbon\\<environment>\\<entity> or ribbon\\<environment>\\application and returns the file paths. Shows the definitions, not the result for one user or record. A table not requested in the last minutes can take 1-2 minutes while Dataverse builds its ribbon, then about a second; after a timeout, call again. Modern command-bar buttons (appaction records) are not included.")]
    public static string Ribbon(
        [Description("Table logical name, e.g. 'account'. Required when scope is 'entity' or 'both'.")] string? entityName = null,
        [Description("Optional words from the button or command id, e.g. 'Send for Approval'; all words must occur. On-screen labels are not in the ribbon XML. Also finds standard buttons (e.g. 'Deactivate') and commands whose button was removed. Default: all customised buttons.")] string? button = null,
        [Description("Which ribbon to retrieve: 'entity', 'application', or 'both'. Default 'entity'.")] string scope = "entity",
        [Description("Entity ribbon location filter: 'All', 'Form', 'HomepageGrid', or 'SubGrid'. Default 'All'. Ignored for the application ribbon.")] string locationFilter = "All",
        [Description("Write the full ribbon XML to disk and return paths instead of the rules. Default false; 'button' is then ignored.")] bool fullXml = false,
        [Description("Optional environment name (see d365_list_environments) to read from instead of the session's active one. Does not switch the session.")] string? environment = null)
    {
        var (environmentName, client) = DataverseConnection.Resolve(environment);
        var ribbonScope = ParseScope(scope);
        var filter = ParseLocationFilter(locationFilter);
        var needsEntity = ribbonScope is RibbonScope.Entity or RibbonScope.Both;

        if (needsEntity)
        {
            if (string.IsNullOrWhiteSpace(entityName))
            {
                throw new ArgumentException($"entityName is required when scope is '{scope}'.");
            }
            if (!Regex.IsMatch(entityName, "^[a-z][a-z0-9_]*$"))
            {
                throw new ArgumentException(
                    $"'{entityName}' is not a valid table logical name (a lowercase letter first, then letters, digits, or underscores).");
            }
        }

        // Retrieve and parse everything first; a service fault or unreadable package
        // must never leave partial files on disk.
        var pending = new List<PendingRibbon>();

        if (needsEntity)
        {
            var resp = (RetrieveEntityRibbonResponse)client.Execute(new RetrieveEntityRibbonRequest
            {
                EntityName = entityName!,
                RibbonLocationFilter = filter
            });
            pending.Add(new PendingRibbon("entity", entityName, ExtractParts(resp.CompressedEntityXml)));
        }

        if (ribbonScope is RibbonScope.Application or RibbonScope.Both)
        {
            var resp = (RetrieveApplicationRibbonResponse)client.Execute(new RetrieveApplicationRibbonRequest());
            pending.Add(new PendingRibbon("application", null, ExtractParts(resp.CompressedApplicationRibbonXml)));
        }

        if (!fullXml)
        {
            return Json(new
            {
                environment = environmentName,
                scope,
                // One summary per ribbon: both define the same command ids, and a table can override them.
                ribbons = pending.Select(p => new { type = p.Type, entity = p.Entity, rules = RibbonSummary.Summarize(p.Parts, button) })
            });
        }

        var files = new List<object>();
        var counts = new RibbonCounts();

        foreach (var ribbon in pending)
        {
            var dirOs = Path.Combine(SolutionTools.ExportDir(), "ribbon", environmentName, ribbon.Type == "entity" ? ribbon.Entity! : "application");
            Directory.CreateDirectory(dirOs);
            // A previous run may have written more parts; stale ribbon_N.xml files would mislead.
            foreach (var stale in Directory.GetFiles(dirOs, "ribbon*.xml"))
            {
                File.Delete(stale);
            }

            // Entity ribbon with a single part is written as ribbon.xml; otherwise indexed.
            var single = ribbon.Type == "entity" && ribbon.Parts.Count == 1;
            string? firstPath = null;
            long totalBytes = 0;

            for (var i = 0; i < ribbon.Parts.Count; i++)
            {
                var fileName = single ? "ribbon.xml" : $"ribbon_{i}.xml";
                var fileOs = Path.Combine(dirOs, fileName);
                File.WriteAllText(fileOs, ribbon.Parts[i].ToString());

                totalBytes += new FileInfo(fileOs).Length;
                firstPath ??= Path.GetFullPath(fileOs);
                counts.Add(ribbon.Parts[i]);
            }

            if (ribbon.Type == "entity")
            {
                files.Add(new { type = ribbon.Type, entity = ribbon.Entity, path = firstPath, sizeBytes = totalBytes, partCount = ribbon.Parts.Count });
            }
            else
            {
                files.Add(new { type = ribbon.Type, path = firstPath, sizeBytes = totalBytes, partCount = ribbon.Parts.Count });
            }
        }

        return Json(new
        {
            environment = environmentName,
            scope,
            files,
            summary = new
            {
                commandDefinitionCount = counts.CommandDefinitions,
                enableRuleCount = counts.EnableRules,
                displayRuleCount = counts.DisplayRules,
                buttonCount = counts.Buttons
            },
            note = "Full merged ribbon written to disk. Leave fullXml out to get the resolved button rules instead. Modern Power Fx command-bar commands are NOT included (they live in Dataverse appaction records, not RibbonDiffXml)."
        });
    }

    private enum RibbonScope { Entity, Application, Both }

    private static RibbonScope ParseScope(string scope) => scope.Trim().ToLowerInvariant() switch
    {
        "entity" => RibbonScope.Entity,
        "application" => RibbonScope.Application,
        "both" => RibbonScope.Both,
        _ => throw new ArgumentException($"Invalid scope '{scope}'. Allowed: entity, application, both.")
    };

    private static RibbonLocationFilters ParseLocationFilter(string filter) => filter.Trim().ToLowerInvariant() switch
    {
        "all" => RibbonLocationFilters.All,
        "form" => RibbonLocationFilters.Form,
        "homepagegrid" => RibbonLocationFilters.HomepageGrid,
        "subgrid" => RibbonLocationFilters.SubGrid,
        _ => throw new ArgumentException($"Invalid locationFilter '{filter}'. Allowed: All, Form, HomepageGrid, SubGrid.")
    };

    // The ribbon retrieve messages return an OPC ZIP package that can hold multiple
    // XML parts (especially the application ribbon). Enumerate the XML parts and
    // skip the package's own metadata entries.
    private static List<XDocument> ExtractParts(byte[] package)
    {
        var parts = new List<XDocument>();
        if (package is null || package.Length == 0)
        {
            return parts;
        }

        using var stream = new MemoryStream(package);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        foreach (var entry in archive.Entries)
        {
            if (entry.FullName.Equals("[Content_Types].xml", StringComparison.OrdinalIgnoreCase)
                || entry.FullName.StartsWith("_rels/", StringComparison.OrdinalIgnoreCase)
                || entry.FullName.Contains("/_rels/", StringComparison.OrdinalIgnoreCase)
                || !entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
                || entry.Length == 0)
            {
                continue;
            }

            using var reader = new StreamReader(entry.Open());
            parts.Add(XDocument.Parse(reader.ReadToEnd()));
        }
        return parts;
    }

    private sealed record PendingRibbon(string Type, string? Entity, List<XDocument> Parts);

    private sealed class RibbonCounts
    {
        public int CommandDefinitions { get; private set; }
        public int EnableRules { get; private set; }
        public int DisplayRules { get; private set; }
        public int Buttons { get; private set; }

        public void Add(XDocument doc)
        {
            foreach (var element in doc.Descendants())
            {
                switch (element.Name.LocalName)
                {
                    case "CommandDefinition": CommandDefinitions++; break;
                    case "EnableRule": EnableRules++; break;
                    case "DisplayRule": DisplayRules++; break;
                    case "Button": Buttons++; break;
                }
            }
        }
    }
}
