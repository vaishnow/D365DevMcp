using System.ComponentModel;
using Microsoft.Crm.Sdk.Messages;
using Microsoft.PowerPlatform.Dataverse.Client;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Metadata;
using Microsoft.Xrm.Sdk.Query;
using ModelContextProtocol.Server;
using static D365DevMcp.ToolJson;

namespace D365DevMcp.Tools;

[McpServerToolType]
public static class AuditTools
{
    [McpServerTool(Name = "d365_audit", ReadOnly = true), Description("Who changed what on one record, newest first: time (UTC), user, action and each changed column with old and new value (no old: it was empty, no new: it was cleared). Create and Delete list the values instead. Works for deleted records too. A missing change does not prove nothing changed: columnsNotAudited are never recorded, 'note' says when auditing is off, a change made just now can appear late, and old entries are deleted (retentionDays is the current setting, -1 = kept forever; older entries may have had a shorter one). total also counts auditSettingChanges (auditing switched on or off for the table, a column or the environment). A money column's _base twin is left out when it changed identically. For changes across a table (e.g. who deleted contacts) query the audit table with d365_fetchxml; its objecttypecode filter needs the number from the entity table (logicalname, objecttypecode).")]
    public static string Audit(
        [Description("Table logical name, e.g. 'md_unit'.")] string table,
        [Description("Record GUID.")] string id,
        [Description("Optional column logical name: only changes to this column.")] string? column = null,
        [Description("Maximum entries per page (1-100). Default 20.")] int top = 20,
        [Description("1-based page number; keep the other arguments the same while moreRecords is true. Default 1.")] int page = 1,
        [Description("Characters kept per text value. Default 500; Dataverse itself keeps about 5000.")] int maxChars = 500,
        [Description("Optional environment name (see d365_list_environments) to read from instead of the session's active one. Does not switch the session.")] string? environment = null)
    {
        var target = new EntityReference(table.Trim().ToLowerInvariant(), DataTools.ParseId(id));
        column = string.IsNullOrWhiteSpace(column) ? null : column.Trim().ToLowerInvariant();
        maxChars = Math.Clamp(maxChars, 50, 5000);
        var (environmentName, client) = DataverseConnection.Resolve(environment);

        var metadata = ((RetrieveEntityResponse)client.Execute(new RetrieveEntityRequest
        {
            LogicalName = target.LogicalName,
            EntityFilters = EntityFilters.Entity | EntityFilters.Attributes
        })).EntityMetadata;
        var attribute = metadata.Attributes.FirstOrDefault(a => a.LogicalName == column);
        if (column is not null && attribute is null)
        {
            throw new ArgumentException($"Column '{column}' does not exist on table '{table}'. Use d365_get_table to inspect its columns.");
        }

        var paging = new PagingInfo { PageNumber = Math.Max(page, 1), Count = Math.Clamp(top, 1, 100), ReturnTotalRecordCount = true };
        var history = column is null
            ? ((RetrieveRecordChangeHistoryResponse)client.Execute(
                new RetrieveRecordChangeHistoryRequest { Target = target, PagingInfo = paging })).AuditDetailCollection
            : ((RetrieveAttributeChangeHistoryResponse)client.Execute(
                new RetrieveAttributeChangeHistoryRequest { Target = target, AttributeLogicalName = column, PagingInfo = paging })).AuditDetailCollection;

        // Audit switched on or off for the table, a column or the organization comes back with every record of the table,
        // even for an id that does not exist.
        var settings = history.AuditDetails.Where(IsSettingChange).ToList();
        var entries = history.AuditDetails.Except(settings).ToList();
        var (organizationAudits, retentionDays) = OrganizationAudit(client);
        return Json(new
        {
            environment = environmentName,
            table = target.LogicalName,
            id = target.Id,
            name = entries.Select(e => e.AuditRecord?.GetAttributeValue<EntityReference>("objectid")?.Name).FirstOrDefault(n => n is not null),
            total = history.TotalRecordCount,
            moreRecords = history.MoreRecords,
            retentionDays,
            note = Note(organizationAudits, metadata.IsAuditEnabled?.Value, column, attribute?.IsAuditEnabled?.Value, entries.Count == 0),
            // Editable columns only: the others never change after creation or are calculated.
            columnsNotAudited = column is null
                ? NullIfEmpty(metadata.Attributes
                    .Where(a => a.IsAuditEnabled?.Value == false && a.IsValidForUpdate == true && a.AttributeOf is null)
                    .Select(a => a.LogicalName).Order())
                : null,
            entries = entries.Select(e => Entry(e, maxChars)),
            auditSettingChanges = settings.Count == 0 ? null : settings.Select(s => SettingChange(s.AuditRecord, metadata.Attributes))
        });
    }

    private static string[]? NullIfEmpty(IEnumerable<string> names) => names.ToArray() is { Length: > 0 } list ? list : null;

    private static bool IsSettingChange(AuditDetail detail) =>
        detail.AuditRecord?.GetAttributeValue<EntityReference>("objectid")?.Id == Guid.Empty;

    /// <summary>Why the history can be incomplete, so that a missing change is not read as "nobody changed it".</summary>
    internal static string? Note(bool? organization, bool? table, string? column, bool? columnAudited, bool empty)
    {
        var off = organization == false ? "this environment" : table == false ? "this table" : columnAudited == false ? $"column '{column}'" : null;
        var notes = new[]
        {
            off is null ? null : $"Auditing is off for {off}: changes are not being recorded now.",
            empty ? "No entries for this record on this page. That does not prove nothing changed: check the id, retentionDays, whether auditing was on at the time, and whether the change is only minutes old." : null
        };
        return notes.Any(n => n is not null) ? string.Join(" ", notes.OfType<string>()) : null;
    }

    internal static object Entry(AuditDetail detail, int maxChars)
    {
        var record = detail.AuditRecord;
        var values = detail as AttributeAuditDetail;
        var (before, after) = (Values(values?.OldValue, maxChars), Values(values?.NewValue, maxChars));
        var operation = record?.GetAttributeValue<OptionSetValue>("operation")?.Value;
        return new
        {
            when = record?.GetAttributeValue<DateTime?>("createdon"),
            by = User(record, "userid"),
            callingUser = User(record, "callinguserid"),
            action = record is null ? null : ActionName(record),
            changes = values is null || operation is 1 or 3 ? null : Changes(values, before, after),
            values = values is null ? null : operation switch { 1 => after, 3 => before, _ => null },
            // Column number to name; the platform has no values for them any more.
            columnsDeletedSince = values?.DeletedAttributes is { Count: > 0 } deleted ? deleted.Values : null,
            share = detail is ShareAuditDetail share
                ? new { with = DataTools.Flatten(share.Principal), oldRights = share.OldPrivileges.ToString(), newRights = share.NewPrivileges.ToString() }
                : null,
            relationship = detail is RelationshipAuditDetail relation
                ? new { name = relation.RelationshipName, records = relation.TargetRecords.Select(DataTools.Flatten) }
                : null,
            detail = detail is RolePrivilegeAuditDetail ? "Role privileges changed; the privileges are not listed here." : null
        };
    }

    private static Dictionary<string, object> Changes(AttributeAuditDetail raw, Dictionary<string, object?> before, Dictionary<string, object?> after)
    {
        var changes = before.Keys.Union(after.Keys).Order().ToDictionary(
            c => c, c => (object)new { old = before.GetValueOrDefault(c), @new = after.GetValueOrDefault(c) });
        // Anonymous types compare by value, so this is "same old and same new".
        return changes
            .Where(c => !(c.Key.EndsWith("_base") && IsMoney(raw, c.Key) && changes.TryGetValue(c.Key[..^"_base".Length], out var money) && money.Equals(c.Value)))
            .ToDictionary();
    }

    private static bool IsMoney(AttributeAuditDetail raw, string column) =>
        (raw.NewValue?.GetAttributeValue<object>(column) ?? raw.OldValue?.GetAttributeValue<object>(column)) is Money;

    private static Dictionary<string, object?> Values(Entity? entity, int maxChars) => entity is null
        ? []
        : entity.Attributes.OrderBy(a => a.Key).ToDictionary(
            a => a.Key,
            a => a.Value switch
            {
                string text => PluginTools.Head(text, maxChars),
                // The old side is stored with ten decimals: 45.0000000000 and 45 are the same amount.
                Money money when !entity.FormattedValues.Contains(a.Key) => Trim(money.Value),
                decimal number => Trim(number),
                _ => DataTools.Compact(a.Value, entity.FormattedValues.Contains(a.Key) ? entity.FormattedValues[a.Key] : null)
            });

    private static object Trim(decimal value) => value / 1.0000000000000000000000000000m;

    private static object SettingChange(Entity record, AttributeMetadata[] attributes) => new
    {
        when = record.GetAttributeValue<DateTime?>("createdon"),
        by = User(record, "userid"),
        action = ActionName(record),
        // For these events the mask is the number of the one column that was switched on or off.
        column = int.TryParse(record.GetAttributeValue<string>("attributemask"), out var number)
            ? attributes.FirstOrDefault(a => a.ColumnNumber == number)?.LogicalName ?? $"column number {number}"
            : null
    };

    private static string? User(Entity? record, string key) =>
        record?.GetAttributeValue<EntityReference>(key) is { } user ? user.Name ?? user.Id.ToString() : null;

    private static string? ActionName(Entity record) => record.FormattedValues.Contains("action")
        ? record.FormattedValues["action"]
        : record.GetAttributeValue<OptionSetValue>("action")?.Value.ToString();

    // Nulls when the user may not read the organization row. -1 days means entries are kept forever.
    private static (bool? Enabled, int? RetentionDays) OrganizationAudit(ServiceClient client)
    {
        try
        {
            var org = client.Retrieve("organization", client.ConnectedOrgId, new ColumnSet("isauditenabled", "auditretentionperiodv2"));
            return (org.GetAttributeValue<bool?>("isauditenabled"), org.GetAttributeValue<int?>("auditretentionperiodv2"));
        }
        catch
        {
            return (null, null);
        }
    }
}
