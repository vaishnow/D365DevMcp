using System.ComponentModel;
using System.Text.Json;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Metadata;
using ModelContextProtocol.Server;
using D365DevMcp;

namespace D365DevMcp.Tools;

[McpServerToolType]
public static class MetadataTools
{
    [McpServerTool(Name = "d365_list_tables", ReadOnly = true), Description("List Dataverse tables (entities), optionally filtered by a name substring. Returns logical name, display name, schema name, and key attributes.")]
    public static string ListTables(
        [Description("Optional case-insensitive substring matched against logical or display name. Omit to list all tables.")] string? filter = null)
    {
        var client = DataverseConnection.Current;
        var resp = (RetrieveAllEntitiesResponse)client.Execute(new RetrieveAllEntitiesRequest
        {
            EntityFilters = EntityFilters.Entity,
            RetrieveAsIfPublished = true
        });

        var tables = resp.EntityMetadata
            .Where(e => string.IsNullOrWhiteSpace(filter)
                || (e.LogicalName?.Contains(filter, StringComparison.OrdinalIgnoreCase) ?? false)
                || (LabelOf(e.DisplayName)?.Contains(filter, StringComparison.OrdinalIgnoreCase) ?? false))
            .OrderBy(e => e.LogicalName)
            .Select(e => new
            {
                logicalName = e.LogicalName,
                displayName = LabelOf(e.DisplayName),
                schemaName = e.SchemaName,
                isCustom = e.IsCustomEntity == true,
                primaryIdAttribute = e.PrimaryIdAttribute,
                primaryNameAttribute = e.PrimaryNameAttribute
            })
            .ToList();

        return Json(new { count = tables.Count, tables });
    }

    [McpServerTool(Name = "d365_get_table", ReadOnly = true), Description("Get one Dataverse table with its columns. Pass the table logical name, e.g. 'account'.")]
    public static string GetTable(
        [Description("Logical name of the table, e.g. 'account' or 'new_project'.")] string logicalName)
    {
        var client = DataverseConnection.Current;
        var resp = (RetrieveEntityResponse)client.Execute(new RetrieveEntityRequest
        {
            LogicalName = logicalName,
            EntityFilters = EntityFilters.Entity | EntityFilters.Attributes,
            RetrieveAsIfPublished = true
        });
        var e = resp.EntityMetadata;

        var columns = e.Attributes
            .OrderBy(a => a.LogicalName)
            .Select(a => new
            {
                logicalName = a.LogicalName,
                displayName = LabelOf(a.DisplayName),
                type = a.AttributeType?.ToString(),
                isCustom = a.IsCustomAttribute == true,
                isPrimaryId = a.IsPrimaryId == true,
                isPrimaryName = a.IsPrimaryName == true
            })
            .ToList();

        return Json(new
        {
            logicalName = e.LogicalName,
            displayName = LabelOf(e.DisplayName),
            schemaName = e.SchemaName,
            isCustom = e.IsCustomEntity == true,
            primaryIdAttribute = e.PrimaryIdAttribute,
            primaryNameAttribute = e.PrimaryNameAttribute,
            columnCount = columns.Count,
            columns
        });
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
        [Description("Optional unmanaged solution unique name to add this column to. Omit to leave it only in the Default solution.")] string? solution = null)
    {
        var client = DataverseConnection.Current;
        WriteGuard.Ensure(client, "d365_create_column");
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

    private static string Json(object value) =>
        JsonSerializer.Serialize(value, new JsonSerializerOptions { WriteIndented = true });
}
