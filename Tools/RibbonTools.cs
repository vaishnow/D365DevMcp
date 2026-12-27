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
    [McpServerTool(Name = "d365_retrieve_full_ribbon", Destructive = false, Idempotent = true), Description(
        "Retrieve the COMPLETE merged ribbon (all out-of-box + custom command, enable, and display definitions, plus button/group layout) for an entity and/or the application ribbon, and write it to disk as pretty-printed XML under the export directory (DATAVERSE_EXPORT_DIR, default %LOCALAPPDATA%\\d365-developers-mcp\\exports) in ribbon\\<entity> or ribbon\\application. Returns full file paths. Unlike a solution's RibbonDiffXml, this includes base/system commands. Note: modern Power Fx command-bar commands are NOT included (they live in Dataverse appaction records).")]
    public static string RetrieveFullRibbon(
        [Description("Table logical name, e.g. 'account'. Required when scope is 'entity' or 'both'.")] string? entityName = null,
        [Description("Which ribbon to retrieve: 'entity', 'application', or 'both'. Default 'entity'.")] string scope = "entity",
        [Description("Entity ribbon location filter: 'All', 'Form', 'HomepageGrid', or 'SubGrid'. Default 'All'. Ignored for the application ribbon.")] string locationFilter = "All")
    {
        var client = DataverseConnection.Current;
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

        var files = new List<object>();
        var counts = new RibbonCounts();

        foreach (var ribbon in pending)
        {
            var dirOs = Path.Combine(SolutionTools.ExportDir(), "ribbon", ribbon.Type == "entity" ? ribbon.Entity! : "application");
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
            scope,
            files,
            summary = new
            {
                commandDefinitionCount = counts.CommandDefinitions,
                enableRuleCount = counts.EnableRules,
                displayRuleCount = counts.DisplayRules,
                buttonCount = counts.Buttons
            },
            note = "Full merged ribbon written to disk. Open the file paths to inspect base + custom commands, then trace Button.Command -> CommandDefinition -> EnableRules/DisplayRules. Modern Power Fx command-bar commands are NOT included (they live in Dataverse appaction records, not RibbonDiffXml)."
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
