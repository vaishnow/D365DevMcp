using System.Collections.Concurrent;
using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using System.Xml.Linq;
using Microsoft.PowerPlatform.Dataverse.Client;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Metadata;
using Microsoft.Xrm.Sdk.Query;
using ModelContextProtocol.Server;
using D365DevMcp;
using static D365DevMcp.ToolJson;

namespace D365DevMcp.Tools;

[McpServerToolType]
public static class DataTools
{
    [McpServerTool(Name = "d365_fetchxml", ReadOnly = true), Description("Run a FetchXML query. Returns {count, page, moreRecords, pagingCookie, records}; each record has id, logicalName and its columns, with option sets, lookups, money, dates and booleans as {value, label}. Returns at most maxRows records (default 50, max 5000) unless the query sets its own count/top. While moreRecords is true, call again with page + 1 and the returned pagingCookie. Paging does not apply to top or aggregate queries.")]
    public static string FetchXml(
        [Description("A complete FetchXML query string.")] string fetchXml,
        [Description("Row cap (1-5000) applied when the query has no count/top of its own. Default 50.")] int maxRows = 50,
        [Description("1-based page number for paging through results. Default 1.")] int page = 1,
        [Description("pagingCookie from the previous page's result, passed with page + 1. Faster and more reliable than page alone on large tables.")] string? pagingCookie = null,
        [Description("Optional environment name (see d365_list_environments) to query instead of the session's active one. Does not switch the session.")] string? environment = null)
    {
        var (_, client) = DataverseConnection.Resolve(environment);
        var result = client.RetrieveMultiple(new FetchExpression(PrepareFetch(fetchXml, maxRows, page, pagingCookie)));
        var records = result.Entities.Select(ToDict).ToList();
        return Json(new
        {
            count = records.Count,
            page,
            moreRecords = result.MoreRecords,
            pagingCookie = result.MoreRecords ? result.PagingCookie : null,
            records
        });
    }

    /// <summary>Validates the query and applies the default row cap and paging attributes.</summary>
    internal static string PrepareFetch(string fetchXml, int maxRows, int page, string? pagingCookie)
    {
        var doc = XDocument.Parse(fetchXml);
        var fetch = doc.Root;
        if (fetch is null || fetch.Name.LocalName != "fetch")
        {
            throw new ArgumentException("fetchXml must be a complete query with a <fetch> root element.");
        }

        var isAggregate = string.Equals(fetch.Attribute("aggregate")?.Value, "true", StringComparison.OrdinalIgnoreCase);
        var hasTop = fetch.Attribute("top") is not null;
        if ((page > 1 || !string.IsNullOrWhiteSpace(pagingCookie)) && (isAggregate || hasTop))
        {
            throw new ArgumentException("page and pagingCookie cannot be used with a top or aggregate query. Remove top (use count) to page.");
        }
        if (isAggregate || hasTop)
        {
            return doc.ToString(SaveOptions.DisableFormatting);
        }

        if (fetch.Attribute("count") is null)
        {
            fetch.SetAttributeValue("count", Math.Clamp(maxRows, 1, 5000));
        }
        if (page > 1)
        {
            fetch.SetAttributeValue("page", page);
        }
        if (!string.IsNullOrWhiteSpace(pagingCookie))
        {
            fetch.SetAttributeValue("paging-cookie", pagingCookie);
        }
        return doc.ToString(SaveOptions.DisableFormatting);
    }

    [McpServerTool(Name = "d365_get_record", ReadOnly = true), Description("Retrieve a single record by table logical name and id. Prefer passing specific columns — omitting them returns every column on the record.")]
    public static string GetRecord(
        [Description("Table logical name, e.g. 'account'.")] string table,
        [Description("Record GUID.")] string id,
        [Description("Comma-separated column logical names, e.g. 'name,telephone1'. Omit to return all columns (can be large).")] string? columns = null)
    {
        var client = DataverseConnection.Current;
        var columnSet = string.IsNullOrWhiteSpace(columns)
            ? new ColumnSet(true)
            : new ColumnSet(columns.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));

        var record = client.Retrieve(table, ParseId(id), columnSet);
        return Json(ToDict(record));
    }

    [McpServerTool(Name = "d365_create_record", Destructive = false, Idempotent = false), Description("Create a record. Values are converted to the correct Dataverse types using table metadata. Lookups: pass {\"logicalName\":\"account\",\"id\":\"<guid>\"} (a bare GUID string works when the lookup has a single target table). Option sets: pass the numeric value. Returns the new record id.")]
    public static string CreateRecord(
        [Description("Table logical name, e.g. 'account'.")] string table,
        [Description("JSON object of column logical names to values, e.g. {\"name\":\"Contoso\",\"numberofemployees\":500}.")] string valuesJson)
    {
        var client = WriteGuard.Ensure("d365_create_record");
        var entity = new Entity(table);
        ApplyValues(client, entity, valuesJson);
        var id = client.Create(entity);
        return Json(new { created = true, table, id });
    }

    [McpServerTool(Name = "d365_update_record", Destructive = true, Idempotent = true), Description("Update a record by id. Changed columns are converted to the correct Dataverse types using table metadata (lookups as {\"logicalName\":\"...\",\"id\":\"...\"}, option sets as numeric values). Pass null to clear a column.")]
    public static string UpdateRecord(
        [Description("Table logical name.")] string table,
        [Description("Record GUID.")] string id,
        [Description("JSON object of column logical names to new values.")] string valuesJson)
    {
        var client = WriteGuard.Ensure("d365_update_record");
        var entity = new Entity(table) { Id = ParseId(id) };
        ApplyValues(client, entity, valuesJson);
        client.Update(entity);
        return Json(new { updated = true, table, id });
    }

    [McpServerTool(Name = "d365_delete_record", Destructive = true, Idempotent = true), Description("Delete a record by table logical name and id. This is permanent.")]
    public static string DeleteRecord(
        [Description("Table logical name.")] string table,
        [Description("Record GUID.")] string id)
    {
        var client = WriteGuard.Ensure("d365_delete_record");
        client.Delete(table, ParseId(id));
        return Json(new { deleted = true, table, id });
    }

    private static readonly ConcurrentDictionary<string, Dictionary<string, AttributeMetadata>> MetadataCache = new();

    private static void ApplyValues(ServiceClient client, Entity entity, string valuesJson)
    {
        var map = JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(valuesJson)
            ?? throw new ArgumentException("valuesJson must be a JSON object.");

        var attributes = GetAttributes(client, entity.LogicalName);
        foreach (var (key, element) in map)
        {
            if (!attributes.TryGetValue(key, out var meta))
            {
                // Column may have been created after we cached this table's metadata.
                attributes = GetAttributes(client, entity.LogicalName, refresh: true);
                if (!attributes.TryGetValue(key, out meta))
                {
                    throw new ArgumentException(
                        $"Column '{key}' does not exist on table '{entity.LogicalName}'. Use d365_get_table to inspect its columns.");
                }
            }
            entity[key] = ConvertValue(meta, element);
        }
    }

    internal static Dictionary<string, AttributeMetadata> GetAttributes(ServiceClient client, string table, bool refresh = false)
    {
        // Keyed per org: the same table differs between environments.
        var key = $"{client.ConnectedOrgId}:{table}";
        if (refresh)
        {
            MetadataCache.TryRemove(key, out _);
        }

        return MetadataCache.GetOrAdd(key, _ =>
        {
            var resp = (RetrieveEntityResponse)client.Execute(new RetrieveEntityRequest
            {
                LogicalName = table,
                EntityFilters = EntityFilters.Attributes,
                RetrieveAsIfPublished = true
            });
            return resp.EntityMetadata.Attributes.ToDictionary(a => a.LogicalName, a => a);
        });
    }

    internal static object? ConvertValue(AttributeMetadata meta, JsonElement element)
    {
        if (element.ValueKind == JsonValueKind.Null)
        {
            return null;
        }

        return meta.AttributeType switch
        {
            AttributeTypeCode.String or AttributeTypeCode.Memo =>
                element.ValueKind == JsonValueKind.String ? element.GetString() : element.GetRawText(),
            AttributeTypeCode.Integer => AsInt(element),
            AttributeTypeCode.BigInt => AsLong(element),
            AttributeTypeCode.Boolean => element.GetBoolean(),
            AttributeTypeCode.Double => AsDouble(element),
            AttributeTypeCode.Decimal => AsDecimal(element),
            AttributeTypeCode.Money => new Money(AsDecimal(element)),
            AttributeTypeCode.DateTime => AsDateTime(meta.LogicalName, element),
            AttributeTypeCode.Uniqueidentifier => AsGuid(meta.LogicalName, element),
            AttributeTypeCode.Picklist or AttributeTypeCode.State or AttributeTypeCode.Status =>
                new OptionSetValue(AsInt(element)),
            AttributeTypeCode.Lookup or AttributeTypeCode.Customer or AttributeTypeCode.Owner =>
                ToEntityReference(meta, element),
            AttributeTypeCode.Virtual when meta is MultiSelectPicklistAttributeMetadata =>
                new OptionSetValueCollection(element.EnumerateArray().Select(e => new OptionSetValue(AsInt(e))).ToList()),
            _ => throw new ArgumentException(
                $"Column '{meta.LogicalName}' is of type {meta.AttributeType}, which this server cannot set. " +
                "Supported: text, whole number, decimal, double, money, boolean, datetime, option set, lookup, GUID, multi-select option set.")
        };
    }

    private static EntityReference ToEntityReference(AttributeMetadata meta, JsonElement element)
    {
        if (element.ValueKind == JsonValueKind.Object)
        {
            var logicalName = element.TryGetProperty("logicalName", out var ln) ? ln.GetString() : null;
            var idText = element.TryGetProperty("id", out var idEl) ? idEl.GetString() : null;
            if (string.IsNullOrWhiteSpace(logicalName) || !Guid.TryParse(idText, out var objectId))
            {
                throw new ArgumentException(
                    $"Lookup '{meta.LogicalName}' needs {{\"logicalName\":\"<table>\",\"id\":\"<guid>\"}}.");
            }
            return new EntityReference(logicalName, objectId);
        }

        // Bare GUID — only unambiguous when the lookup has exactly one target table.
        var targets = (meta as LookupAttributeMetadata)?.Targets;
        if (targets is { Length: 1 }
            && element.ValueKind == JsonValueKind.String
            && Guid.TryParse(element.GetString(), out var id))
        {
            return new EntityReference(targets[0], id);
        }

        throw new ArgumentException(
            $"Lookup '{meta.LogicalName}' targets [{string.Join(", ", targets ?? [])}]. " +
            "Pass {\"logicalName\":\"<table>\",\"id\":\"<guid>\"} to disambiguate.");
    }

    private static Guid ParseId(string id) =>
        Guid.TryParse(id, out var guid)
            ? guid
            : throw new ArgumentException($"'{id}' is not a valid record GUID.");

    private static int AsInt(JsonElement e) =>
        e.ValueKind == JsonValueKind.String ? int.Parse(e.GetString()!, CultureInfo.InvariantCulture) : e.GetInt32();

    private static long AsLong(JsonElement e) =>
        e.ValueKind == JsonValueKind.String ? long.Parse(e.GetString()!, CultureInfo.InvariantCulture) : e.GetInt64();

    private static double AsDouble(JsonElement e) =>
        e.ValueKind == JsonValueKind.String ? double.Parse(e.GetString()!, CultureInfo.InvariantCulture) : e.GetDouble();

    private static decimal AsDecimal(JsonElement e) =>
        e.ValueKind == JsonValueKind.String ? decimal.Parse(e.GetString()!, CultureInfo.InvariantCulture) : e.GetDecimal();

    private static DateTime AsDateTime(string column, JsonElement e) =>
        e.ValueKind == JsonValueKind.String
            ? DateTime.Parse(e.GetString()!, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind)
            : throw new ArgumentException($"Column '{column}' expects an ISO 8601 datetime string, e.g. \"2026-06-06T10:00:00Z\".");

    private static Guid AsGuid(string column, JsonElement e) =>
        e.ValueKind == JsonValueKind.String && Guid.TryParse(e.GetString(), out var guid)
            ? guid
            : throw new ArgumentException($"Column '{column}' expects a GUID string.");

    internal static Dictionary<string, object?> ToDict(Entity entity)
    {
        var dict = new Dictionary<string, object?>
        {
            ["id"] = entity.Id,
            ["logicalName"] = entity.LogicalName
        };
        foreach (var attribute in entity.Attributes)
        {
            var raw = Flatten(attribute.Value);
            // Dataverse returns a display string for option sets, lookups, money,
            // dates, and booleans. Surface it so the agent reads "Active", not 0.
            dict[attribute.Key] = entity.FormattedValues.Contains(attribute.Key)
                ? new { value = raw, label = entity.FormattedValues[attribute.Key] }
                : raw;
        }
        return dict;
    }

    internal static object? Flatten(object? value) => value switch
    {
        AliasedValue aliased => Flatten(aliased.Value),
        EntityReference reference => new { id = reference.Id, logicalName = reference.LogicalName, name = reference.Name },
        OptionSetValue option => option.Value,
        Money money => money.Value,
        _ => value
    };
}
