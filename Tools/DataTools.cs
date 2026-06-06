using System.ComponentModel;
using System.Text.Json;
using Microsoft.PowerPlatform.Dataverse.Client;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using ModelContextProtocol.Server;

namespace D365DevMcp.Tools;

[McpServerToolType]
public static class DataTools
{
    [McpServerTool(Name = "d365_fetchxml"), Description("Run a FetchXML query and return matching records as JSON. Best for reads with filters, joins, ordering, or aggregates.")]
    public static string FetchXml(
        ServiceClient client,
        [Description("A complete FetchXML query string.")] string fetchXml)
    {
        var result = client.RetrieveMultiple(new FetchExpression(fetchXml));
        var records = result.Entities.Select(ToDict).ToList();
        return Json(new { count = records.Count, moreRecords = result.MoreRecords, records });
    }

    [McpServerTool(Name = "d365_get_record"), Description("Retrieve a single record by table logical name and id. Optionally limit which columns are returned.")]
    public static string GetRecord(
        ServiceClient client,
        [Description("Table logical name, e.g. 'account'.")] string table,
        [Description("Record GUID.")] string id,
        [Description("Optional comma-separated column logical names. Omit to return all columns.")] string? columns = null)
    {
        var columnSet = string.IsNullOrWhiteSpace(columns)
            ? new ColumnSet(true)
            : new ColumnSet(columns.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));

        var record = client.Retrieve(table, Guid.Parse(id), columnSet);
        return Json(ToDict(record));
    }

    [McpServerTool(Name = "d365_create_record"), Description("Create a record. Provide column values as a JSON object of column logical name to value. Returns the new record id. Lookup/option-set columns must be set with simple values; complex typed writes are not supported here.")]
    public static string CreateRecord(
        ServiceClient client,
        [Description("Table logical name, e.g. 'account'.")] string table,
        [Description("JSON object of column logical names to values, e.g. {\"name\":\"Contoso\",\"telephone1\":\"555-0100\"}.")] string valuesJson)
    {
        var entity = new Entity(table);
        ApplyValues(entity, valuesJson);
        var id = client.Create(entity);
        return Json(new { created = true, table, id });
    }

    [McpServerTool(Name = "d365_update_record"), Description("Update a record by id. Provide changed columns as a JSON object of column logical name to new value.")]
    public static string UpdateRecord(
        ServiceClient client,
        [Description("Table logical name.")] string table,
        [Description("Record GUID.")] string id,
        [Description("JSON object of column logical names to new values.")] string valuesJson)
    {
        var entity = new Entity(table) { Id = Guid.Parse(id) };
        ApplyValues(entity, valuesJson);
        client.Update(entity);
        return Json(new { updated = true, table, id });
    }

    [McpServerTool(Name = "d365_delete_record"), Description("Delete a record by table logical name and id. This is permanent.")]
    public static string DeleteRecord(
        ServiceClient client,
        [Description("Table logical name.")] string table,
        [Description("Record GUID.")] string id)
    {
        client.Delete(table, Guid.Parse(id));
        return Json(new { deleted = true, table, id });
    }

    private static void ApplyValues(Entity entity, string valuesJson)
    {
        var map = JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(valuesJson)
            ?? throw new ArgumentException("valuesJson must be a JSON object.");
        foreach (var (key, element) in map)
        {
            entity[key] = ConvertValue(element);
        }
    }

    private static object? ConvertValue(JsonElement element) => element.ValueKind switch
    {
        JsonValueKind.String => element.GetString(),
        JsonValueKind.Number => element.TryGetInt64(out var l) ? l : element.GetDecimal(),
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        JsonValueKind.Null => null,
        _ => element.ToString()
    };

    private static Dictionary<string, object?> ToDict(Entity entity)
    {
        var dict = new Dictionary<string, object?>
        {
            ["id"] = entity.Id,
            ["logicalName"] = entity.LogicalName
        };
        foreach (var attribute in entity.Attributes)
        {
            dict[attribute.Key] = Flatten(attribute.Value);
        }
        return dict;
    }

    private static object? Flatten(object? value) => value switch
    {
        EntityReference reference => new { id = reference.Id, logicalName = reference.LogicalName, name = reference.Name },
        OptionSetValue option => option.Value,
        Money money => money.Value,
        _ => value
    };

    private static string Json(object value) =>
        JsonSerializer.Serialize(value, new JsonSerializerOptions { WriteIndented = true });
}
