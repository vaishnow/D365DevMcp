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
    [McpServerTool(Name = "d365_fetchxml", ReadOnly = true), Description("Run a FetchXML query. Returns {count, page, pageSize, moreRecords, pagingCookie, records}; each record has id (the primary key, not repeated as a column) and its non-empty columns. Choices and money are {value, label}, lookups {id, logicalName, name}. Other values are {value, label} only where the label adds something: a date without a label is UTC. Text over 2000 characters is cut with a marker, images are '(n bytes)', activity parties show role, party, address and unresolvedName. Name the columns you need: a query for all columns defaults to 10 records, others to 50. While moreRecords is true, call again with page + 1 and the returned pagingCookie. Paging does not apply to top or aggregate queries.")]
    public static string FetchXml(
        [Description("A complete FetchXML query string.")] string fetchXml,
        [Description("Row cap (1-5000) applied when the query has no count/top of its own. Default 50, or 10 when the query asks for all columns.")] int? maxRows = null,
        [Description("1-based page number for paging through results. Default 1. Keep the query and maxRows the same between pages.")] int page = 1,
        [Description("pagingCookie from the previous page's result, passed with page + 1. Faster and more reliable than page alone on large tables.")] string? pagingCookie = null,
        [Description("Optional environment name (see d365_list_environments) to query instead of the session's active one. Does not switch the session.")] string? environment = null,
        [Description("Return everything uncut: all labels, logicalName, long text, image bytes, complete activity parties. Default false.")] bool full = false)
    {
        var (_, client) = DataverseConnection.Resolve(environment);
        var fetch = PrepareFetch(fetchXml, maxRows, page, pagingCookie);
        var result = client.RetrieveMultiple(new FetchExpression(fetch));
        var records = result.Entities.Select(e => ToDict(e, full)).ToList();
        return Json(new
        {
            count = records.Count,
            page,
            pageSize = (int?)XElement.Parse(fetch).Attribute("count"),
            moreRecords = result.MoreRecords,
            pagingCookie = result.MoreRecords ? result.PagingCookie : null,
            records
        });
    }

    /// <summary>Validates the query and applies the default row cap and paging attributes.</summary>
    internal static string PrepareFetch(string fetchXml, int? maxRows, int page, string? pagingCookie)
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
            // Without any <attribute> Dataverse returns every column, same as <all-attributes/>.
            var allColumns = fetch.Descendants("all-attributes").Any() || !fetch.Descendants("attribute").Any();
            fetch.SetAttributeValue("count", Math.Clamp(maxRows ?? (allColumns ? 10 : 50), 1, 5000));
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

    [McpServerTool(Name = "d365_get_record", ReadOnly = true), Description("Retrieve a single record by table logical name and id. Prefer passing specific columns — omitting them returns every non-empty column on the record. Values are shaped as in d365_fetchxml.")]
    public static string GetRecord(
        [Description("Table logical name, e.g. 'account'.")] string table,
        [Description("Record GUID.")] string id,
        [Description("Comma-separated column logical names, e.g. 'name,telephone1'. Omit to return all columns (can be large).")] string? columns = null,
        [Description("Return everything uncut: all labels, logicalName, long text, image bytes, complete activity parties. Default false.")] bool full = false,
        [Description("Optional environment name (see d365_list_environments) to read from instead of the session's active one. Does not switch the session.")] string? environment = null)
    {
        var (_, client) = DataverseConnection.Resolve(environment);
        var columnSet = string.IsNullOrWhiteSpace(columns)
            ? new ColumnSet(true)
            : new ColumnSet(columns.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));

        var record = client.Retrieve(table, ParseId(id), columnSet);
        return Json(ToDict(record, full));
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

    internal static Guid ParseId(string id) =>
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

    private const int MaxText = 2000;

    /// <summary>One record as a dictionary. By default without repeated ids and labels; <paramref name="full"/> keeps everything.</summary>
    internal static Dictionary<string, object?> ToDict(Entity entity, bool full = false)
    {
        var dict = new Dictionary<string, object?>();
        // Grouped and count rows have no id.
        if (full || entity.Id != Guid.Empty)
        {
            dict["id"] = entity.Id;
        }
        if (full)
        {
            dict["logicalName"] = entity.LogicalName;
        }
        foreach (var attribute in entity.Attributes)
        {
            // Dataverse returns a display string for option sets, lookups, money,
            // dates, and booleans. Surface it so the agent reads "Active", not 0.
            var label = entity.FormattedValues.Contains(attribute.Key) ? entity.FormattedValues[attribute.Key] : null;
            if (full)
            {
                dict[attribute.Key] = WithLabel(attribute.Value, label);
            }
            else if (entity.Id == Guid.Empty || attribute.Value is not Guid id || id != entity.Id) // the primary key column repeats id
            {
                dict[attribute.Key] = Compact(attribute.Value, label);
            }
        }
        return dict;
    }

    private static object? WithLabel(object? value, string? label) =>
        label is null ? Flatten(value) : new { value = Flatten(value), label };

    /// <summary>Keeps the label only where it says something the value does not.</summary>
    internal static object? Compact(object? value, string? label) => value switch
    {
        AliasedValue aliased => Compact(aliased.Value, label),
        EntityReference reference => Flatten(reference),
        OptionSetValueCollection options => new { value = options.Select(o => o.Value), label },
        EntityCollection rows => rows.Entities.Select(r => r.LogicalName == "activityparty" ? Party(r) : ToDict(r)),
        byte[] bytes => $"({bytes.Length} bytes)",
        string text when text.Length > MaxText =>
            $"{text[..MaxText]} ...(truncated, {text.Length} characters in total; full=true returns all)",
        // Other labels matter: on "Do not allow emails", false is shown as "Allow".
        bool flag when label == (flag ? "Yes" : "No") => flag,
        DateTime date when label is not null && ShowsOtherTime(date, label) => date,
        // Fiscal periods are numbers whose meaning ("Quarter 1 FY2023") is only in the label.
        int or long or decimal or double when label is not null && !label.Any(char.IsLetter) => value,
        _ => WithLabel(value, label)
    };

    // The label is in the user's time zone. A different clock time means the raw value is UTC and enough on its own. A
    // date-only label can be a day off from the raw value, and an equal time can be a time-zone-independent column.
    private static bool ShowsOtherTime(DateTime date, string label) =>
        label.Contains(':')
        && !label.Contains(date.ToString("H:mm", CultureInfo.InvariantCulture))
        && !label.Contains(date.ToString("h:mm", CultureInfo.InvariantCulture));

    private static object Party(Entity party) => new
    {
        role = party.FormattedValues.Contains("participationtypemask") ? party.FormattedValues["participationtypemask"] : null,
        party = Flatten(party.GetAttributeValue<EntityReference>("partyid")),
        address = party.GetAttributeValue<string>("addressused"),
        unresolvedName = party.GetAttributeValue<string>("unresolvedpartyname")
    };

    internal static object? Flatten(object? value) => value switch
    {
        AliasedValue aliased => Flatten(aliased.Value),
        EntityReference reference => new { id = reference.Id, logicalName = reference.LogicalName, name = reference.Name },
        OptionSetValue option => option.Value,
        Money money => money.Value,
        _ => value
    };
}
