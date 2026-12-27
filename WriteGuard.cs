using Microsoft.PowerPlatform.Dataverse.Client;

namespace D365DevMcp;

/// <summary>
/// Gates Dataverse-mutating tools, in this order:
/// <list type="bullet">
/// <item>DATAVERSE_READONLY - when truthy, blocks every write/delete/publish.</item>
/// <item>DATAVERSE_WRITE_ENVIRONMENTS - when set (e.g. "dev"), writes run only in the
/// listed environment names from DATAVERSE_ENVIRONMENTS; the production guard is skipped.</item>
/// <item>Production guard - otherwise, when the active environment looks like production
/// (whole-token heuristic on the URL host, overridable with DATAVERSE_PRODUCTION), writes
/// are blocked unless DATAVERSE_ALLOW_PROD_WRITES is truthy.</item>
/// </list>
/// Dataverse exposes no production/sandbox flag on the Organization service, so the
/// type is inferred from the URL unless the operator states it explicitly.
/// </summary>
internal static class WriteGuard
{
    // Host tokens (first DNS label split on '-') that mark an environment as NON-production.
    private static readonly HashSet<string> NonProdMarkers = new(StringComparer.OrdinalIgnoreCase)
        { "dev", "test", "uat", "sandbox", "sbox", "qa", "staging", "stg", "demo", "trial", "preview" };

    /// <summary>Every tool that calls <see cref="Ensure"/>; hidden from tools/list in read-only mode.</summary>
    public static readonly HashSet<string> GuardedTools = new(StringComparer.Ordinal)
    {
        "d365_create_record", "d365_update_record", "d365_delete_record",
        "d365_create_column", "d365_create_global_optionset", "d365_add_optionset_value",
        "d365_publish", "d365_publish_all"
    };

    public static bool ReadOnly => Truthy("DATAVERSE_READONLY");

    public static bool ProdWritesAllowed => Truthy("DATAVERSE_ALLOW_PROD_WRITES");

    /// <summary>
    /// Whether the URL-host heuristic runs. On by default; set DATAVERSE_PROD_HEURISTIC
    /// to a falsy value to rely only on the explicit DATAVERSE_PRODUCTION flag.
    /// </summary>
    public static bool HeuristicEnabled
    {
        get
        {
            var value = Environment.GetEnvironmentVariable("DATAVERSE_PROD_HEURISTIC");
            return string.IsNullOrWhiteSpace(value) || Truthy("DATAVERSE_PROD_HEURISTIC");
        }
    }

    /// <summary>
    /// Environment names allowed to take writes (DATAVERSE_WRITE_ENVIRONMENTS, comma separated),
    /// or null when unset. Names must exist in DATAVERSE_ENVIRONMENTS.
    /// </summary>
    public static IReadOnlySet<string>? WriteEnvironments
    {
        get
        {
            var raw = Environment.GetEnvironmentVariable("DATAVERSE_WRITE_ENVIRONMENTS");
            if (string.IsNullOrWhiteSpace(raw))
            {
                return null;
            }
            var names = new HashSet<string>(
                raw.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries),
                StringComparer.OrdinalIgnoreCase);
            var unknown = names.Where(n => !DataverseConnection.Environments.ContainsKey(n)).ToList();
            if (unknown.Count > 0)
            {
                throw new InvalidOperationException(
                    $"DATAVERSE_WRITE_ENVIRONMENTS names unknown environment(s): {string.Join(", ", unknown)}. " +
                    $"Configured: {string.Join(", ", DataverseConnection.Environments.Keys)}.");
            }
            return names;
        }
    }

    /// <summary>
    /// True when the host is treated as production. An explicit DATAVERSE_PRODUCTION
    /// (true/false) wins. Otherwise, when the heuristic is enabled, see
    /// <see cref="IsProductionHost"/>. Heuristic disabled and no explicit flag: production (fail safe).
    /// </summary>
    public static bool IsProduction(string? host)
    {
        var explicitFlag = Environment.GetEnvironmentVariable("DATAVERSE_PRODUCTION");
        if (!string.IsNullOrWhiteSpace(explicitFlag))
        {
            return Truthy("DATAVERSE_PRODUCTION");
        }
        return !HeuristicEnabled || IsProductionHost(host);
    }

    /// <summary>
    /// Whole-token match on the first DNS label: "dev-crm-contoso" is non-production (token "dev"),
    /// but "devcontoso" alone is production. Unknown host: production (fail safe).
    /// </summary>
    internal static bool IsProductionHost(string? host)
    {
        if (string.IsNullOrWhiteSpace(host))
        {
            return true;
        }
        var firstLabel = host.Trim().Split('.')[0];
        return !firstLabel.Split('-').Any(NonProdMarkers.Contains);
    }

    /// <summary>Host of a URL ("https://x.crm.dynamics.com/" -> "x.crm.dynamics.com"); the input when not a URL.</summary>
    public static string? HostOf(string? url) =>
        Uri.TryCreate(url, UriKind.Absolute, out var uri) ? uri.Host : url;

    /// <summary>Whether mutating tools may run against environment <paramref name="env"/> at <paramref name="host"/>.</summary>
    public static bool WritesAllowed(string env, string? host) => BlockReason(env, host) is null;

    /// <summary>
    /// Throws if the given mutating tool must not run against the active environment; otherwise
    /// returns that environment's client. The environment is read once, so the check and the
    /// write always target the same org even if the session switches mid-call.
    /// </summary>
    public static ServiceClient Ensure(string tool)
    {
        if (!GuardedTools.Contains(tool))
        {
            throw new InvalidOperationException($"Internal error: '{tool}' calls WriteGuard.Ensure but is missing from WriteGuard.GuardedTools.");
        }
        var env = DataverseConnection.Active;
        var configuredHost = HostOf(DataverseConnection.Environments[env]);
        // Check before connecting so a blocked environment never prompts a sign-in. Skipped when the URL is
        // unknown up front (DATAVERSE_CONNECTION_STRING): an empty host would read as production.
        if (!string.IsNullOrWhiteSpace(configuredHost) && BlockReason(env, configuredHost) is { } early)
        {
            throw new InvalidOperationException($"'{tool}' is blocked: {early}");
        }
        var client = DataverseConnection.For(env);
        // Re-check the host the client actually reached (redirects, discovery, connection string).
        var reason = BlockReason(env, client.ConnectedOrgUriActual?.Host ?? configuredHost);
        if (reason is not null)
        {
            throw new InvalidOperationException($"'{tool}' is blocked: {reason}");
        }
        return client;
    }

    /// <summary>
    /// Publisher prefix new schema names must start with (DATAVERSE_REQUIRED_PREFIX, "md" or "md_"),
    /// normalized to end in '_'; null when unset (any prefix).
    /// </summary>
    public static string? RequiredPrefix
    {
        get
        {
            var value = Environment.GetEnvironmentVariable("DATAVERSE_REQUIRED_PREFIX")?.Trim().TrimEnd('_');
            return string.IsNullOrEmpty(value) ? null : $"{value}_";
        }
    }

    /// <summary>Whether schema changes must name an unmanaged solution (DATAVERSE_REQUIRE_SOLUTION).</summary>
    public static bool SolutionRequired => Truthy("DATAVERSE_REQUIRE_SOLUTION");

    /// <summary>
    /// Throws when a schema change breaks the configured standards. Call before <see cref="Ensure"/>, so it fails
    /// without a sign-in. Pass a null <paramref name="newName"/> when changing an existing component.
    /// </summary>
    public static void EnsureSchemaStandards(string? newName, string? solution)
    {
        var prefix = RequiredPrefix;
        if (newName is not null && prefix is not null
            && !newName.Trim().StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException(
                $"'{newName}' must start with the publisher prefix '{prefix}' (DATAVERSE_REQUIRED_PREFIX).");
        }
        // Naming the Default solution is the same as naming none.
        if (SolutionRequired
            && (string.IsNullOrWhiteSpace(solution) || solution.Trim().Equals("Default", StringComparison.OrdinalIgnoreCase)))
        {
            throw new ArgumentException(
                "Pass 'solution' with the unique name of an unmanaged solution other than Default (DATAVERSE_REQUIRE_SOLUTION). " +
                "See d365_list_solutions with unmanagedOnly=true.");
        }
    }

    private static string? BlockReason(string env, string? host)
    {
        if (ReadOnly)
        {
            return "DATAVERSE_READONLY is set. Unset it to allow writes.";
        }
        var allowed = WriteEnvironments;
        if (allowed is not null)
        {
            return allowed.Contains(env)
                ? null
                : $"environment '{env}' is not in DATAVERSE_WRITE_ENVIRONMENTS ({string.Join(", ", allowed)}).";
        }
        if (IsProduction(host) && !ProdWritesAllowed)
        {
            return $"environment '{env}' ({host}) looks like PRODUCTION. " +
                "Set DATAVERSE_ALLOW_PROD_WRITES=true to allow writes, DATAVERSE_PRODUCTION=false if this is not production, " +
                "or list the writable environments in DATAVERSE_WRITE_ENVIRONMENTS.";
        }
        return null;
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
