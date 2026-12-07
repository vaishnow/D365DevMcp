using System.ServiceModel;
using System.Text;
using Microsoft.Xrm.Sdk;

namespace D365DevMcp;

/// <summary>
/// Turns a tool exception into text the model can act on. The MCP SDK only forwards
/// McpException messages to the client, so everything else would arrive as a generic
/// "An error occurred invoking ..." line. No stack traces; capped length.
/// </summary>
internal static class ErrorText
{
    private const int MaxLength = 3000;
    private const int TraceTail = 1500;

    private static readonly Dictionary<int, string> Hints = new()
    {
        [unchecked((int)0x80040217)] = "The record, table or column does not exist here. Check the id, the logical names and the active environment (d365_whoami).",
        [unchecked((int)0x80041103)] = "A column in the query does not exist. Check it with d365_get_column or d365_get_table.",
        [unchecked((int)0x80041102)] = "A table in the query does not exist. Check it with d365_list_tables.",
        [unchecked((int)0x80040220)] = "The signed-in user lacks a privilege (named above). Run d365_whoami and ask an admin for that privilege.",
        [unchecked((int)0x80040299)] = "The signed-in user lacks read privilege on this record or table. Run d365_whoami and ask an admin.",
        [unchecked((int)0x8004F506)] = "The column is secured by field security. Ask an admin for a field security profile that grants access.",
        [-2147015902] = "Throttled by Dataverse service protection limits (requests). Wait and retry.",
        [-2147015903] = "Throttled by Dataverse service protection limits (execution time). Wait and retry.",
        [-2147015898] = "Throttled by Dataverse service protection limits (concurrent requests). Wait and retry.",
    };

    public static string Describe(Exception ex, string env)
    {
        var text = new StringBuilder($"env '{env}': ");
        var fault = Chain(ex).OfType<FaultException<OrganizationServiceFault>>().FirstOrDefault()?.Detail;
        if (fault is null)
        {
            // Our own validation errors and wrapper exceptions: the distinct messages down the chain.
            text.Append(string.Join(" -> ", Chain(ex).Select(e => e.Message).Distinct()));
            return Cap(text.ToString());
        }

        text.Append($"{fault.Message} (0x{fault.ErrorCode:X8})");
        if (Hints.TryGetValue(fault.ErrorCode, out var hint))
        {
            text.Append($"\nHint: {hint}");
        }
        if (fault.InnerFault?.Message is { Length: > 0 } inner && inner != fault.Message)
        {
            text.Append($"\nInner fault: {inner}");
        }
        foreach (var (key, value) in fault.ErrorDetails ?? new ErrorDetailCollection())
        {
            // Api*Key entries are platform internals (one carries a full server stack trace).
            if (!key.StartsWith("Api", StringComparison.Ordinal) && !string.IsNullOrWhiteSpace(value?.ToString()))
            {
                text.Append($"\n{key}: {value}");
            }
        }
        if (!string.IsNullOrWhiteSpace(fault.TraceText))
        {
            var trace = fault.TraceText.Trim();
            text.Append($"\nPlugin trace (tail): {trace[Math.Max(0, trace.Length - TraceTail)..]}");
        }
        return Cap(text.ToString());
    }

    private static IEnumerable<Exception> Chain(Exception ex)
    {
        for (var current = ex; current is not null; current = current.InnerException)
        {
            yield return current;
        }
    }

    private static string Cap(string text) =>
        text.Length <= MaxLength ? text : text[..MaxLength] + " ...(truncated)";
}
