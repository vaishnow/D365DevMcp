using System.Collections.Concurrent;
using System.Data.Common;
using Microsoft.PowerPlatform.Dataverse.Client;

namespace D365DevMcp;

/// <summary>
/// Builds connected <see cref="ServiceClient"/>s from environment configuration.
/// Auth is selectable: set DATAVERSE_CONNECTION_STRING directly, or set
/// DATAVERSE_AUTH_TYPE (ClientSecret | Certificate | OAuth) plus its variables.
/// DATAVERSE_ENVIRONMENTS ("dev=https://...;qa=https://...") names several
/// environments; the first is the default and d365_use_environment switches.
/// Each MCP client session runs its own process, so the active environment is per session.
/// </summary>
internal static class DataverseConnection
{
    private static readonly Dictionary<string, string> Urls = ParseEnvironments(
        Environment.GetEnvironmentVariable("DATAVERSE_ENVIRONMENTS"),
        Environment.GetEnvironmentVariable("DATAVERSE_URL"));
    private static readonly ConcurrentDictionary<string, Lazy<ServiceClient>> Clients =
        new(StringComparer.OrdinalIgnoreCase);

    public static IReadOnlyDictionary<string, string> Environments => Urls;

    public static string Active { get; private set; } = Urls.Keys.First();

    public static ServiceClient Current => For(Active);

    public static bool IsConnected(string name) =>
        Clients.TryGetValue(name, out var lazy) && lazy.IsValueCreated;

    /// <summary>Connects to <paramref name="name"/> first, then makes it active.</summary>
    public static ServiceClient Use(string name)
    {
        var (key, client) = Resolve(name);
        Active = key;
        return client;
    }

    /// <summary>
    /// The configured environment name and its client for one call: <paramref name="environment"/>
    /// when given (case-insensitive), else the active one. Does not change <see cref="Active"/>.
    /// </summary>
    public static (string Name, ServiceClient Client) Resolve(string? environment)
    {
        var key = string.IsNullOrWhiteSpace(environment)
            ? Active
            : Urls.Keys.FirstOrDefault(k => string.Equals(k, environment.Trim(), StringComparison.OrdinalIgnoreCase))
                ?? throw new ArgumentException(
                    $"Unknown environment '{environment}'. Configured: {string.Join(", ", Urls.Keys)}.");
        return (key, For(key));
    }

    internal static ServiceClient For(string name)
    {
        var lazy = Clients.GetOrAdd(name, n => new Lazy<ServiceClient>(() => Create(Urls[n])));
        try
        {
            return lazy.Value;
        }
        catch
        {
            // Lazy caches exceptions; drop it so the next call retries the sign-in.
            Clients.TryRemove(new KeyValuePair<string, Lazy<ServiceClient>>(name, lazy));
            throw;
        }
    }

    /// <summary>Parses "name=url;name=url" (DATAVERSE_ENVIRONMENTS); unset falls back to one "default" env.</summary>
    internal static Dictionary<string, string> ParseEnvironments(string? raw, string? fallbackUrl)
    {
        var urls = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (string.IsNullOrWhiteSpace(raw))
        {
            // shortcut: DATAVERSE_CONNECTION_STRING stays single-env; use DATAVERSE_ENVIRONMENTS for several.
            urls["default"] = fallbackUrl ?? "";
            return urls;
        }

        foreach (var entry in raw.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var parts = entry.Split('=', 2, StringSplitOptions.TrimEntries);
            if (parts.Length != 2 || parts[0].Length == 0 || parts[1].Length == 0)
            {
                throw new InvalidOperationException(
                    $"Bad DATAVERSE_ENVIRONMENTS entry '{entry}'. Expected name=url;name=url.");
            }
            urls[parts[0]] = parts[1];
        }
        return urls;
    }

    /// <summary>
    /// True when configuration selects the interactive OAuth flow (browser sign-in),
    /// i.e. AuthType=OAuth with no password and no explicit connection string.
    /// </summary>
    public static bool IsInteractiveOAuth =>
        string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("DATAVERSE_CONNECTION_STRING"))
        && string.Equals(
            (Environment.GetEnvironmentVariable("DATAVERSE_AUTH_TYPE") ?? "").Trim(),
            "OAuth",
            StringComparison.OrdinalIgnoreCase)
        && string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("DATAVERSE_PASSWORD"));

    private static ServiceClient Create(string url)
    {
        var client = new ServiceClient(BuildConnectionString(url));
        if (!client.IsReady)
        {
            var error = client.LastError;
            client.Dispose();
            throw new InvalidOperationException($"Dataverse connection to {url} failed: {error}");
        }
        return client;
    }

    private static string BuildConnectionString(string url)
    {
        var explicitConn = Environment.GetEnvironmentVariable("DATAVERSE_CONNECTION_STRING");
        if (!string.IsNullOrWhiteSpace(explicitConn))
        {
            return explicitConn;
        }

        if (string.IsNullOrWhiteSpace(url))
        {
            throw new InvalidOperationException(
                "Missing required environment variable: DATAVERSE_URL (or DATAVERSE_ENVIRONMENTS).");
        }
        var authType = (Environment.GetEnvironmentVariable("DATAVERSE_AUTH_TYPE") ?? "ClientSecret").Trim();

        return authType.ToLowerInvariant() switch
        {
            "clientsecret" => Join(
                ("AuthType", "ClientSecret"), ("Url", url),
                ("ClientId", Require("DATAVERSE_CLIENT_ID")),
                ("ClientSecret", Require("DATAVERSE_CLIENT_SECRET"))),

            "certificate" => Join(
                ("AuthType", "Certificate"), ("Url", url),
                ("ClientId", Require("DATAVERSE_CLIENT_ID")),
                ("Thumbprint", Require("DATAVERSE_CERT_THUMBPRINT"))),

            // User account (e.g. an admin). With a password set, signs in
            // non-interactively; without one, prompts interactively.
            "oauth" => BuildOAuth(url),

            _ => throw new InvalidOperationException(
                $"Unknown DATAVERSE_AUTH_TYPE '{authType}'. Use ClientSecret, Certificate, or OAuth.")
        };
    }

    // Uses Microsoft's sample dev ClientId. MSAL on .NET (Core) only accepts a loopback
    // redirect, so http://localhost (the app:// sample URI is .NET Framework only).
    private static string BuildOAuth(string url)
    {
        (string, string)[] connection =
        [
            ("AuthType", "OAuth"), ("Url", url),
            ("Username", Require("DATAVERSE_USERNAME")),
            ("ClientId", "51f81489-12ee-4a9e-aaae-a2591f45987d"),
            ("RedirectUri", "http://localhost")
        ];

        var password = Environment.GetEnvironmentVariable("DATAVERSE_PASSWORD");
        if (!string.IsNullOrWhiteSpace(password))
        {
            // Username/password (ROPC). Does NOT work with MFA or conditional access.
            return Join([.. connection, ("Password", password), ("LoginPrompt", "Never")]);
        }

        // Interactive sign-in: supports MFA and conditional access. The persisted
        // token cache means the user completes MFA once, not on every run. The cache is
        // looked up by Username, so signing in as another account prompts on every start.
        return Join([.. connection, ("TokenCacheStorePath", TokenCachePath()), ("LoginPrompt", "Auto")]);
    }

    // Quotes values that contain ';', '=' or quotes (e.g. a client secret), which plain concatenation would break.
    private static string Join(params (string Key, string Value)[] parts)
    {
        var builder = new DbConnectionStringBuilder();
        foreach (var (key, value) in parts)
        {
            builder[key] = value;
        }
        return builder.ConnectionString;
    }

    private static string TokenCachePath()
    {
        var custom = Environment.GetEnvironmentVariable("DATAVERSE_TOKEN_CACHE_PATH");
        var path = !string.IsNullOrWhiteSpace(custom)
            ? custom
            : Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "d365-developers-mcp",
                "tokencache.bin");

        var directory = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }
        return path;
    }

    private static string Require(string name) =>
        Environment.GetEnvironmentVariable(name)
        ?? throw new InvalidOperationException($"Missing required environment variable: {name}");
}
