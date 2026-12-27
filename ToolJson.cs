using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace D365DevMcp;

/// <summary>One serializer for every tool result: compact (no indentation) and nulls omitted, to save model tokens.</summary>
internal static class ToolJson
{
    private static readonly JsonSerializerOptions Options = new()
    {
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        // Output is read by a model, never embedded in HTML: keep accents and quotes literal (fewer tokens).
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
    };

    public static string Json(object value) => JsonSerializer.Serialize(value, Options);
}
