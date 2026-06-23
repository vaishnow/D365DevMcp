using Microsoft.PowerPlatform.Dataverse.Client;

namespace D365DevMcp;

/// <summary>
/// Gates Dataverse-mutating tools. Two independent guards:
/// <list type="bullet">
/// <item>DATAVERSE_READONLY — when truthy, blocks every write/delete/publish.</item>
/// <item>Production guard — when the connected environment looks like production
/// (heuristic on the URL host, overridable with DATAVERSE_PRODUCTION), writes are
/// blocked unless DATAVERSE_ALLOW_PROD_WRITES is truthy.</item>
/// </list>
/// Dataverse exposes no production/sandbox flag on the Organization service, so the
/// type is inferred from the URL unless the operator states it explicitly.
/// </summary>
internal static class WriteGuard
{
    // Host substrings that mark an environment as NON-production.
    private static readonly string[] NonProdMarkers =
        ["dev", "test", "uat", "sandbox", "sbox", "qa", "staging", "stg", "demo", "trial", "preview"];

    public static bool ReadOnly => Truthy("DATAVERSE_READONLY");

    public static bool ProdWritesAllowed => Truthy("DATAVERSE_ALLOW_PROD_WRITES");

    /// <summary>
    /// True when the connected environment is treated as production. An explicit
    /// DATAVERSE_PRODUCTION (true/false) wins; otherwise the URL host is matched
    /// against <see cref="NonProdMarkers"/>. An unknown URL is treated as production.
    /// </summary>
    public static bool IsProduction(ServiceClient client)
    {
        var explicitFlag = Environment.GetEnvironmentVariable("DATAVERSE_PRODUCTION");
        if (!string.IsNullOrWhiteSpace(explicitFlag))
        {
            return Truthy("DATAVERSE_PRODUCTION");
        }

        var host = (client.ConnectedOrgUriActual?.Host
            ?? Environment.GetEnvironmentVariable("DATAVERSE_URL"))?.ToLowerInvariant();
        if (string.IsNullOrWhiteSpace(host))
        {
            return true; // Can't tell — fail safe.
        }
        return !NonProdMarkers.Any(host.Contains);
    }

    /// <summary>Throws if the given mutating tool must not run against this environment.</summary>
    public static void Ensure(ServiceClient client, string tool)
    {
        if (ReadOnly)
        {
            throw new InvalidOperationException(
                $"'{tool}' is blocked: DATAVERSE_READONLY is set. Unset it to allow writes.");
        }
        if (IsProduction(client) && !ProdWritesAllowed)
        {
            throw new InvalidOperationException(
                $"'{tool}' is blocked: the connected environment '{client.ConnectedOrgFriendlyName}' looks like PRODUCTION. " +
                "Set DATAVERSE_ALLOW_PROD_WRITES=true to allow writes, or DATAVERSE_PRODUCTION=false if this is not production.");
        }
    }

    private static bool Truthy(string name)
    {
        var value = Environment.GetEnvironmentVariable(name)?.Trim();
        return value is not null
            && (value.Equals("1", StringComparison.OrdinalIgnoreCase)
                || value.Equals("true", StringComparison.OrdinalIgnoreCase)
                || value.Equals("yes", StringComparison.OrdinalIgnoreCase)
                || value.Equals("on", StringComparison.OrdinalIgnoreCase));
    }
}
