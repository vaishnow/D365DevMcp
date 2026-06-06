using System.ComponentModel;
using System.Text.Json;
using Microsoft.Crm.Sdk.Messages;
using Microsoft.PowerPlatform.Dataverse.Client;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using ModelContextProtocol.Server;

namespace D365DevMcp.Tools;

[McpServerToolType]
public static class SolutionTools
{
    [McpServerTool(Name = "d365_list_solutions"), Description("List visible solutions in the environment. Returns unique name, friendly name, version, and managed flag.")]
    public static string ListSolutions(
        ServiceClient client,
        [Description("If true, list only unmanaged solutions. Default false.")] bool unmanagedOnly = false)
    {
        var query = new QueryExpression("solution")
        {
            ColumnSet = new ColumnSet("uniquename", "friendlyname", "version", "ismanaged"),
            Criteria = new FilterExpression()
        };
        query.Criteria.AddCondition("isvisible", ConditionOperator.Equal, true);
        if (unmanagedOnly)
        {
            query.Criteria.AddCondition("ismanaged", ConditionOperator.Equal, false);
        }

        var result = client.RetrieveMultiple(query);
        var solutions = result.Entities
            .Select(e => new
            {
                uniqueName = e.GetAttributeValue<string>("uniquename"),
                friendlyName = e.GetAttributeValue<string>("friendlyname"),
                version = e.GetAttributeValue<string>("version"),
                isManaged = e.GetAttributeValue<bool>("ismanaged")
            })
            .OrderBy(s => s.uniqueName)
            .ToList();

        return Json(new { count = solutions.Count, solutions });
    }

    [McpServerTool(Name = "d365_export_solution"), Description("Export a solution and write the .zip to a local file path. Returns the path and byte size.")]
    public static string ExportSolution(
        ServiceClient client,
        [Description("Unique name of the solution to export.")] string uniqueName,
        [Description("Absolute file path to write the .zip to, e.g. 'C:\\\\temp\\\\MySolution.zip'.")] string outputPath,
        [Description("Export as managed. Default false (unmanaged).")] bool managed = false)
    {
        var resp = (ExportSolutionResponse)client.Execute(new ExportSolutionRequest
        {
            SolutionName = uniqueName,
            Managed = managed
        });

        File.WriteAllBytes(outputPath, resp.ExportSolutionFile);
        return Json(new { exported = true, uniqueName, managed, path = outputPath, bytes = resp.ExportSolutionFile.Length });
    }

    [McpServerTool(Name = "d365_publish"), Description("Publish specific tables (entities) by logical name. Preferred way to publish after metadata changes (e.g. d365_create_column) — publishes only what changed. Pass one or more comma-separated table logical names.")]
    public static string Publish(
        ServiceClient client,
        [Description("Comma-separated table logical names to publish, e.g. 'account,contact'.")] string tables)
    {
        var names = tables.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        if (names.Length == 0)
        {
            throw new ArgumentException("Provide at least one table logical name.");
        }

        var entitiesXml = string.Concat(names.Select(n => $"<entity>{n}</entity>"));
        client.Execute(new PublishXmlRequest
        {
            ParameterXml = $"<importexportxml><entities>{entitiesXml}</entities></importexportxml>"
        });

        return Json(new { published = true, tables = names });
    }

    [McpServerTool(Name = "d365_publish_all"), Description("Publish ALL customizations in the environment. Heavier fallback — prefer d365_publish to publish only the tables you changed.")]
    public static string PublishAll(ServiceClient client)
    {
        client.Execute(new PublishAllXmlRequest());
        return Json(new { published = true });
    }

    private static string Json(object value) =>
        JsonSerializer.Serialize(value, new JsonSerializerOptions { WriteIndented = true });
}
