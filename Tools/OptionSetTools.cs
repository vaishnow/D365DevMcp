using System.ComponentModel;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.PowerPlatform.Dataverse.Client;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Metadata;
using ModelContextProtocol.Server;
using static D365DevMcp.ToolJson;

namespace D365DevMcp.Tools;

[McpServerToolType]
public static class OptionSetTools
{
    [McpServerTool(Name = "d365_create_global_optionset", Destructive = false, Idempotent = false), Description("Create a global choice (option set) with one or more initial options. Run d365_publish_all afterward to surface it in the UI. Returns the new option-set id and the value assigned to each option (Dataverse auto-assigns values you omit).")]
    public static string CreateGlobalOptionSet(
        [Description("Schema name of the global choice including the publisher prefix, e.g. 'new_status'.")] string name,
        [Description("Display label shown in the UI, e.g. 'Status'.")] string displayName,
        [Description("Initial options as a JSON array, e.g. [{\"label\":\"Open\"},{\"label\":\"Closed\",\"value\":100000001}]. Omit an option's value to let Dataverse auto-assign one using the publisher prefix.")] string options,
        [Description("Optional description for the choice.")] string? description = null,
        [Description("Optional unmanaged solution unique name to add this choice to. Omit to leave it only in the Default solution, unless the server requires a solution.")] string? solution = null)
    {
        WriteGuard.EnsureSchemaStandards(name, solution);
        var client = WriteGuard.Ensure("d365_create_global_optionset");

        var logicalName = name.ToLowerInvariant();
        if (!Regex.IsMatch(logicalName, "^[a-z0-9_]+$"))
        {
            throw new ArgumentException(
                $"'{name}' is not a valid global choice name (lowercase letters, digits, underscores only).");
        }

        List<OptionInput>? parsed;
        try
        {
            parsed = JsonSerializer.Deserialize<List<OptionInput>>(options, OptionJson);
        }
        catch (JsonException ex)
        {
            throw new ArgumentException(
                "options must be a JSON array like [{\"label\":\"Open\"},{\"label\":\"Closed\",\"value\":100000001}]. " + ex.Message);
        }
        if (parsed is null || parsed.Count == 0)
        {
            throw new ArgumentException("Provide at least one option, e.g. [{\"label\":\"Open\"}].");
        }

        var optionSet = new OptionSetMetadata
        {
            Name = logicalName,
            DisplayName = Lbl(displayName),
            IsGlobal = true,
            OptionSetType = OptionSetType.Picklist
        };
        if (description is not null)
        {
            optionSet.Description = Lbl(description);
        }
        foreach (var option in parsed)
        {
            if (string.IsNullOrWhiteSpace(option.Label))
            {
                throw new ArgumentException("Each option needs a non-empty 'label'.");
            }
            // Options is a get-only collection — populate via Add. A null value auto-assigns.
            optionSet.Options.Add(new OptionMetadata(Lbl(option.Label), option.Value));
        }

        var request = new CreateOptionSetRequest { OptionSet = optionSet };
        if (!string.IsNullOrWhiteSpace(solution))
        {
            request.SolutionUniqueName = solution;
        }
        var response = (CreateOptionSetResponse)client.Execute(request);

        // The create response carries only the id; read back to report assigned option values.
        var (_, created) = ReadPicklist(client, logicalName);
        return Json(new { created = true, name = logicalName, optionSetId = response.OptionSetId, options = created, solution });
    }

    [McpServerTool(Name = "d365_add_optionset_value", Destructive = false, Idempotent = false), Description("Add one option to an existing global choice. Run d365_publish_all afterward. Returns the value assigned to the new option.")]
    public static string AddOptionSetValue(
        [Description("Schema name of the existing global choice, e.g. 'new_status'.")] string optionSetName,
        [Description("Display label of the new option, e.g. 'In Progress'.")] string label,
        [Description("Optional explicit integer value. Omit to let Dataverse auto-assign one using the publisher prefix.")] int? value = null,
        [Description("Optional description for the option.")] string? description = null,
        [Description("Optional unmanaged solution unique name to add the change to. Can be required by the server.")] string? solution = null)
    {
        WriteGuard.EnsureSchemaStandards(null, solution); // existing choice: its prefix may be legacy
        var client = WriteGuard.Ensure("d365_add_optionset_value");

        var request = new InsertOptionValueRequest
        {
            OptionSetName = optionSetName,
            Label = Lbl(label),
            Value = value
        };
        if (description is not null)
        {
            request.Description = Lbl(description);
        }
        if (!string.IsNullOrWhiteSpace(solution))
        {
            request.SolutionUniqueName = solution;
        }

        var response = (InsertOptionValueResponse)client.Execute(request);
        return Json(new { added = true, optionSet = optionSetName, value = response.NewOptionValue, solution });
    }

    [McpServerTool(Name = "d365_get_optionset", ReadOnly = true), Description("Read a global choice (option set) and its options by schema name, e.g. 'new_status'. Works for global choices only — not local (column-level) choices. Returns each option's value and label.")]
    public static string GetOptionSet(
        [Description("Schema name of the global choice, e.g. 'new_status'.")] string name,
        [Description("Optional environment name (see d365_list_environments) to read from instead of the session's active one. Does not switch the session.")] string? environment = null)
    {
        var (_, client) = DataverseConnection.Resolve(environment);
        var (set, options) = ReadPicklist(client, name);
        return Json(new
        {
            name = set.Name,
            displayName = LabelOf(set.DisplayName),
            isGlobal = set.IsGlobal == true,
            optionCount = options.Count,
            options
        });
    }

    // Retrieves a global choice by name and returns its picklist metadata + projected options.
    // RetrieveOptionSet works for global choices only; the response is the abstract base type,
    // so branch on OptionSetType before casting (a Boolean global choice is a different type).
    private static (OptionSetMetadata set, List<object> options) ReadPicklist(ServiceClient client, string name)
    {
        var response = (RetrieveOptionSetResponse)client.Execute(new RetrieveOptionSetRequest { Name = name, RetrieveAsIfPublished = true });
        var baseMeta = response.OptionSetMetadata;
        if (baseMeta.OptionSetType != OptionSetType.Picklist)
        {
            throw new InvalidOperationException(
                $"Global choice '{name}' is not a Picklist choice (type: {baseMeta.OptionSetType}).");
        }

        var set = (OptionSetMetadata)baseMeta;
        var options = set.Options
            .Select(o => (object)new { value = o.Value, label = LabelOf(o.Label) })
            .ToList();
        return (set, options);
    }

    private sealed record OptionInput(string? Label, int? Value);

    private static readonly JsonSerializerOptions OptionJson = new() { PropertyNameCaseInsensitive = true };

    private static string? LabelOf(Label? label) => label?.UserLocalizedLabel?.Label;

    private static Label Lbl(string text) => new(text, 1033);
}
