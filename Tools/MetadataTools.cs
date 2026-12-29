using System.ComponentModel;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Metadata;
using ModelContextProtocol.Server;
using D365DevMcp;
using static D365DevMcp.ToolJson;

namespace D365DevMcp.Tools;

[McpServerToolType]
public static class MetadataTools
{
    [McpServerTool(Name = "d365_list_tables", ReadOnly = true), Description("List Dataverse tables (entities), optionally filtered by a name substring. Returns logical name, display name and isCustom (only when true), sorted by logical name; use d365_get_table for one table's details.")]
    public static string ListTables(
        [Description("Optional case-insensitive substring matched against logical or display name. Omit to list all tables.")] string? filter = null,
        [Description("Maximum tables to return (1-1000). Default 200.")] int maxRows = 200,
        [Description("Optional environment name (see d365_list_environments) to read from instead of the session's active one. Does not switch the session.")] string? environment = null)
    {
        var (_, client) = DataverseConnection.Resolve(environment);
        maxRows = Math.Clamp(maxRows, 1, 1000);
        var resp = (RetrieveAllEntitiesResponse)client.Execute(new RetrieveAllEntitiesRequest
        {
            EntityFilters = EntityFilters.Entity,
            RetrieveAsIfPublished = true
        });

        var matches = resp.EntityMetadata
            .Where(e => string.IsNullOrWhiteSpace(filter)
                || (e.LogicalName?.Contains(filter, StringComparison.OrdinalIgnoreCase) ?? false)
                || (LabelOf(e.DisplayName)?.Contains(filter, StringComparison.OrdinalIgnoreCase) ?? false))
            .OrderBy(e => e.LogicalName)
            .ToList();
        var tables = matches
            .Take(maxRows)
            .Select(e => new
            {
                logicalName = e.LogicalName,
                displayName = LabelOf(e.DisplayName),
                isCustom = e.IsCustomEntity == true ? true : (bool?)null
            })
            .ToList();

        return Json(new { count = tables.Count, moreRecords = matches.Count > tables.Count, total = matches.Count, tables });
    }

    [McpServerTool(Name = "d365_get_table", ReadOnly = true), Description("Get one Dataverse table with its columns, one line each: 'Type(lookup targets) level | Display Name'. Level: system-required (enforced by Dataverse), required (enforced by apps only), recommended; none shown means optional. Helper columns that only repeat another column (such as ...name of a lookup) are left out and counted. Use filter on wide tables, and d365_get_column for one column's options, limits and flags. Alternate keys are listed when the table has any, with their columns and index status (only Active ones work). objectTypeCode of a custom table differs between environments. relationships=true returns the relationships instead of the columns, by schema name: manyToOne 'lookup column -> table', oneToMany 'child table.its lookup column', manyToMany 'other table via intersect table(own id column, other id column)'. nav= is the Web API navigation property (case-sensitive), shown only when it differs from the lookup column (manyToOne) or the schema name (the others). An intersect table shows 'table and table via ...' without nav=: read one of those two tables for it.")]
    public static string GetTable(
        [Description("Logical name of the table, e.g. 'account' or 'new_project'.")] string logicalName,
        [Description("Optional case-insensitive substring of the column's logical or display name; with relationships=true, of the schema name, other table, lookup column or intersect table.")] string? filter = null,
        [Description("Return each column as an object with all flags, helper columns included; with relationships=true, include the built-in relationships. Without filter or full these are only counted in systemOmitted, and they are not just owner, created by and activities but also business links such as contact to account. Default false.")] bool full = false,
        [Description("Return relationships instead of columns. Default false.")] bool relationships = false,
        [Description("Optional environment name (see d365_list_environments) to read from instead of the session's active one. Does not switch the session.")] string? environment = null)
    {
        var (_, client) = DataverseConnection.Resolve(environment);
        var resp = (RetrieveEntityResponse)client.Execute(new RetrieveEntityRequest
        {
            LogicalName = logicalName,
            // Dataverse returns the alternate keys only together with the attributes.
            EntityFilters = EntityFilters.Entity | EntityFilters.Attributes | (relationships ? EntityFilters.Relationships : 0),
            RetrieveAsIfPublished = true
        });
        return Json(TableResult(resp.EntityMetadata, filter, full, relationships));
    }

    internal static object TableResult(EntityMetadata e, string? filter, bool full, bool relationships = false)
    {
        var attributes = e.Attributes
            .Where(a => string.IsNullOrWhiteSpace(filter)
                || a.LogicalName.Contains(filter, StringComparison.OrdinalIgnoreCase)
                || (LabelOf(a.DisplayName)?.Contains(filter, StringComparison.OrdinalIgnoreCase) ?? false))
            .OrderBy(a => a.LogicalName)
            .ToList();
        var shown = full ? attributes : attributes.Where(a => !IsHelper(a)).ToList();

        return new
        {
            logicalName = e.LogicalName,
            displayName = LabelOf(e.DisplayName),
            schemaName = e.SchemaName,
            isCustom = e.IsCustomEntity == true,
            primaryIdAttribute = e.PrimaryIdAttribute,
            primaryNameAttribute = e.PrimaryNameAttribute,
            entitySetName = e.EntitySetName,
            objectTypeCode = e.ObjectTypeCode,
            keys = e.Keys is { Length: > 0 }
                ? e.Keys.ToDictionary(k => k.LogicalName, k => $"{string.Join(", ", k.KeyAttributes)} | {k.EntityKeyIndexStatus}")
                : null,
            relationships = relationships ? Relationships(e, filter, full) : null,
            totalColumns = e.Attributes.Length,
            columnCount = relationships ? (int?)null : shown.Count,
            helperColumnsOmitted = !relationships && attributes.Count > shown.Count ? attributes.Count - shown.Count : (int?)null,
            columns = relationships ? null : full
                ? (object)shown.Select(a => new
                {
                    logicalName = a.LogicalName,
                    displayName = LabelOf(a.DisplayName),
                    type = a.AttributeType?.ToString(),
                    requiredLevel = a.RequiredLevel?.Value.ToString(),
                    targets = (a as LookupAttributeMetadata)?.Targets,
                    isCustom = a.IsCustomAttribute == true,
                    isPrimaryId = a.IsPrimaryId == true,
                    isPrimaryName = a.IsPrimaryName == true
                })
                : shown.ToDictionary(a => a.LogicalName, ColumnLine)
        };
    }

    private const int MaxRelationships = 200;

    private static object Relationships(EntityMetadata e, string? filter, bool full)
    {
        var (system, overLimit) = (0, 0);
        Dictionary<string, string> Lines<T>(T[] all, Func<T, string?[]> names, Func<T, string> line) where T : RelationshipMetadataBase
        {
            var matches = all.Where(r => string.IsNullOrWhiteSpace(filter)
                || names(r).Append(r.SchemaName).Any(n => n?.Contains(filter, StringComparison.OrdinalIgnoreCase) == true)).ToList();
            var shown = full || !string.IsNullOrWhiteSpace(filter) ? matches : matches.Where(r => r.IsCustomRelationship == true).ToList();
            system += matches.Count - shown.Count;
            overLimit += Math.Max(shown.Count - MaxRelationships, 0);
            return shown.OrderByDescending(r => r.IsCustomRelationship == true).ThenBy(r => r.SchemaName).Take(MaxRelationships)
                .ToDictionary(r => r.SchemaName, line);
        }

        var manyToOne = Lines(e.ManyToOneRelationships, r => [r.ReferencedEntity, r.ReferencingAttribute], r =>
            $"{r.ReferencingAttribute} -> {r.ReferencedEntity}{Nav(r.ReferencingEntityNavigationPropertyName, r.ReferencingAttribute)}");
        var oneToMany = Lines(e.OneToManyRelationships, r => [r.ReferencingEntity, r.ReferencingAttribute], r =>
            $"{r.ReferencingEntity}.{r.ReferencingAttribute}{Nav(r.ReferencedEntityNavigationPropertyName, r.SchemaName)}");
        var manyToMany = Lines(e.ManyToManyRelationships, r => r.Entity1LogicalName == r.Entity2LogicalName
                ? [r.Entity1LogicalName, r.IntersectEntityName]
                : [.. new[] { r.Entity1LogicalName, r.Entity2LogicalName }.Where(t => t != e.LogicalName), r.IntersectEntityName],
            r => ManyToManyLine(e.LogicalName, r));
        return new
        {
            manyToOne,
            oneToMany,
            manyToMany,
            systemOmitted = system > 0 ? system : (int?)null,
            overLimitOmitted = overLimit > 0 ? $"{overLimit} (at most {MaxRelationships} per kind; use filter)" : null
        };
    }

    private static string ManyToManyLine(string table, ManyToManyRelationshipMetadata r)
    {
        if (r.Entity1LogicalName == table)
        {
            // shortcut: a table linked to itself shows one navigation property, print both if a real one ever has two names.
            return $"{r.Entity2LogicalName} via {r.IntersectEntityName}({r.Entity1IntersectAttribute}, {r.Entity2IntersectAttribute}){Nav(r.Entity1NavigationPropertyName, r.SchemaName)}";
        }
        // An intersect table lists its own relationship, which is between two other tables.
        return r.Entity2LogicalName == table
            ? $"{r.Entity1LogicalName} via {r.IntersectEntityName}({r.Entity2IntersectAttribute}, {r.Entity1IntersectAttribute}){Nav(r.Entity2NavigationPropertyName, r.SchemaName)}"
            : $"{r.Entity1LogicalName} and {r.Entity2LogicalName} via {r.IntersectEntityName}({r.Entity1IntersectAttribute}, {r.Entity2IntersectAttribute})";
    }

    private static string Nav(string? name, string expected) => string.IsNullOrEmpty(name) || name == expected ? "" : $" nav={name}";

    // AttributeOf marks columns that belong to another one (lookup and choice names, image urls). An image column points
    // at its own id column, but it is the one people add to the table.
    internal static bool IsHelper(AttributeMetadata a) => a.AttributeOf is not null && a is not ImageAttributeMetadata;

    /// <summary>"Lookup(account,contact) required | Customer". The display name comes last because it can contain anything.</summary>
    internal static string ColumnLine(AttributeMetadata a)
    {
        var level = a.RequiredLevel?.Value switch
        {
            AttributeRequiredLevel.SystemRequired => " system-required",
            AttributeRequiredLevel.ApplicationRequired => " required",
            AttributeRequiredLevel.Recommended => " recommended",
            _ => ""
        };
        var targets = a is LookupAttributeMetadata { Targets.Length: > 0 } lookup ? $"({string.Join(",", lookup.Targets)})" : "";
        return $"{a.AttributeType}{targets}{level}{(LabelOf(a.DisplayName) is { } name ? $" | {name}" : "")}";
    }

    [McpServerTool(Name = "d365_get_column", ReadOnly = true), Description("Get full detail for one column: type, required level, security and audit flags, calculated/rollup/formula source, size limits, lookup targets, and every option value with its labels in all provisioned languages (works for global and local choices, statuscode and statecode). Use it to check a column exists or to decode an option value. Includes unpublished changes. Returns {exists:false} when the column is not on the table.")]
    public static string GetColumn(
        [Description("Table logical name, e.g. 'account'.")] string table,
        [Description("Column logical name, e.g. 'statuscode' or 'md_status'.")] string column,
        [Description("Optional environment name (see d365_list_environments) to read from instead of the session's active one, e.g. to compare a column across environments. Does not switch the session.")] string? environment = null)
    {
        var (_, client) = DataverseConnection.Resolve(environment);
        var name = column.Trim().ToLowerInvariant();
        // Always re-read: the write-path cache would hide columns or options changed since it was filled.
        if (!DataTools.GetAttributes(client, table, refresh: true).TryGetValue(name, out var a))
        {
            return Json(new { exists = false, table, column = name });
        }

        var info = new Dictionary<string, object?>
        {
            ["exists"] = true,
            ["table"] = table,
            ["logicalName"] = a.LogicalName,
            ["schemaName"] = a.SchemaName,
            ["displayName"] = Labels(a.DisplayName),
            ["description"] = Labels(a.Description),
            ["type"] = a.AttributeTypeName?.Value ?? a.AttributeType?.ToString(),
            ["requiredLevel"] = a.RequiredLevel?.Value.ToString(),
            ["isCustom"] = a.IsCustomAttribute,
            ["isManaged"] = a.IsManaged,
            ["isSecured"] = a.IsSecured,
            ["isAuditEnabled"] = a.IsAuditEnabled?.Value,
            ["isValidForCreate"] = a.IsValidForCreate,
            ["isValidForUpdate"] = a.IsValidForUpdate,
            ["isValidForRead"] = a.IsValidForRead,
            ["sourceType"] = a.SourceType switch { 0 => "simple", 1 => "calculated", 2 => "rollup", null => null, var n => n.ToString() },
            ["attributeOf"] = a.AttributeOf
        };

        string? formula = null;
        switch (a)
        {
            case StringAttributeMetadata s:
                (info["maxLength"], info["format"], formula) = (s.MaxLength, s.FormatName?.Value, s.FormulaDefinition);
                break;
            case MemoAttributeMetadata m:
                info["maxLength"] = m.MaxLength;
                break;
            case IntegerAttributeMetadata i:
                (info["min"], info["max"], info["format"], formula) = (i.MinValue, i.MaxValue, i.Format?.ToString(), i.FormulaDefinition);
                break;
            case DecimalAttributeMetadata d:
                (info["precision"], info["min"], info["max"], formula) = (d.Precision, d.MinValue, d.MaxValue, d.FormulaDefinition);
                break;
            case DoubleAttributeMetadata db:
                (info["precision"], info["min"], info["max"]) = (db.Precision, db.MinValue, db.MaxValue);
                break;
            case MoneyAttributeMetadata mo:
                (info["precision"], info["min"], info["max"], formula) = (mo.Precision, mo.MinValue, mo.MaxValue, mo.FormulaDefinition);
                break;
            case DateTimeAttributeMetadata dt:
                (info["format"], info["dateTimeBehavior"], formula) = (dt.Format?.ToString(), dt.DateTimeBehavior?.Value, dt.FormulaDefinition);
                break;
            case LookupAttributeMetadata l:
                info["targets"] = l.Targets;
                break;
            case BooleanAttributeMetadata b:
                formula = b.FormulaDefinition;
                info["optionSet"] = new
                {
                    name = b.OptionSet?.Name,
                    isGlobal = b.OptionSet?.IsGlobal,
                    options = new[] { b.OptionSet?.TrueOption, b.OptionSet?.FalseOption }.OfType<OptionMetadata>().Select(Option)
                };
                break;
            case EnumAttributeMetadata en: // Picklist, State, Status, MultiSelectPicklist
                formula = (en as PicklistAttributeMetadata)?.FormulaDefinition;
                info["optionSet"] = new
                {
                    name = en.OptionSet?.Name,
                    isGlobal = en.OptionSet?.IsGlobal,
                    options = en.OptionSet?.Options.Select(Option)
                };
                break;
        }
        if (!string.IsNullOrWhiteSpace(formula))
        {
            info["formulaDefinition"] = formula.Length <= 2000 ? formula : formula[..2000] + " ...(truncated)";
        }

        return Json(info.Where(kv => kv.Value is not null).ToDictionary());
    }

    private static object Option(OptionMetadata o) => new
    {
        value = o.Value,
        labels = Labels(o.Label),
        state = (o as StatusOptionMetadata)?.State
    };

    // Every provisioned language, keyed by LCID (e.g. 1033 English, 1036 French).
    private static Dictionary<int, string>? Labels(Label? label)
    {
        var labels = label?.LocalizedLabels?
            .Where(l => !string.IsNullOrWhiteSpace(l.Label))
            .DistinctBy(l => l.LanguageCode)
            .ToDictionary(l => l.LanguageCode, l => l.Label);
        return labels is { Count: > 0 } ? labels : null;
    }

    [McpServerTool(Name = "d365_create_column", Destructive = false, Idempotent = false), Description("Create a column on a table. Supported types: String, Integer, Boolean, DateTime, Decimal, Money. Run d365_publish for this table afterward to surface it in the UI. Returns the new column's logical name.")]
    public static string CreateColumn(
        [Description("Logical name of the target table, e.g. 'account'.")] string tableLogicalName,
        [Description("Schema name of the new column including the publisher prefix, e.g. 'new_ProjectCode'.")] string schemaName,
        [Description("Display label shown in the UI, e.g. 'Project Code'.")] string displayName,
        [Description("Column type: String, Integer, Boolean, DateTime, Decimal, or Money.")] string columnType,
        [Description("Optional description for the column.")] string? description = null,
        [Description("For String columns only: maximum length. Default 100.")] int maxLength = 100,
        [Description("Whether the column is required. Default false.")] bool required = false,
        [Description("Optional unmanaged solution unique name to add this column to. Omit to leave it only in the Default solution, unless the server requires a solution.")] string? solution = null)
    {
        WriteGuard.EnsureSchemaStandards(schemaName, solution);
        var client = WriteGuard.Ensure("d365_create_column");
        AttributeMetadata attr = columnType.Trim().ToLowerInvariant() switch
        {
            "string" => new StringAttributeMetadata { MaxLength = maxLength, FormatName = StringFormatName.Text },
            "integer" => new IntegerAttributeMetadata(),
            "boolean" => new BooleanAttributeMetadata
            {
                OptionSet = new BooleanOptionSetMetadata(
                    new OptionMetadata(Lbl("Yes"), 1),
                    new OptionMetadata(Lbl("No"), 0))
            },
            "datetime" => new DateTimeAttributeMetadata { Format = DateTimeFormat.DateAndTime },
            "decimal" => new DecimalAttributeMetadata { Precision = 2 },
            "money" => new MoneyAttributeMetadata { Precision = 2 },
            _ => throw new ArgumentException(
                $"Unsupported columnType '{columnType}'. Use String, Integer, Boolean, DateTime, Decimal, or Money.")
        };

        attr.SchemaName = schemaName;
        attr.LogicalName = schemaName.ToLowerInvariant();
        attr.DisplayName = Lbl(displayName);
        attr.RequiredLevel = new AttributeRequiredLevelManagedProperty(
            required ? AttributeRequiredLevel.ApplicationRequired : AttributeRequiredLevel.None);
        if (description is not null)
        {
            attr.Description = Lbl(description);
        }

        var request = new CreateAttributeRequest
        {
            EntityName = tableLogicalName,
            Attribute = attr
        };
        if (!string.IsNullOrWhiteSpace(solution))
        {
            request.SolutionUniqueName = solution;
        }
        client.Execute(request);

        return Json(new { created = true, table = tableLogicalName, column = attr.LogicalName, solution });
    }

    private static string? LabelOf(Label? label) => label?.UserLocalizedLabel?.Label;

    private static Label Lbl(string text) => new(text, 1033);
}
