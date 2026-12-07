using System.Collections.Concurrent;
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

    public static ServiceClient Current => Get(Active);

    public static bool IsConnected(string name) =>
        Clients.TryGetValue(name, out var lazy) && lazy.IsValueCreated;

    /// <summary>Connects to <paramref name="name"/> first, then makes it active.</summary>
    public static ServiceClient Use(string name)
    {
        var key = Urls.Keys.FirstOrDefault(k => string.Equals(k, name, StringComparison.OrdinalIgnoreCase))
            ?? throw new ArgumentException(
                $"Unknown environment '{name}'. Configured: {string.Join(", ", Urls.Keys)}.");
        var client = Get(key);
        Active = key;
        return client;
    }

    private static ServiceClient Get(string name)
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
            throw new InvalidOperationException(
                $"Dataverse connection failed: {client.LastError}");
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
            "clientsecret" =>
                $"AuthType=ClientSecret;Url={url};" +
                $"ClientId={Require("DATAVERSE_CLIENT_ID")};" +
                $"ClientSecret={Require("DATAVERSE_CLIENT_SECRET")};",

            "certificate" =>
                $"AuthType=Certificate;Url={url};" +
                $"ClientId={Require("DATAVERSE_CLIENT_ID")};" +
                $"Thumbprint={Require("DATAVERSE_CERT_THUMBPRINT")};",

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
        var connection =
            $"AuthType=OAuth;Url={url};" +
            $"Username={Require("DATAVERSE_USERNAME")};" +
            "ClientId=51f81489-12ee-4a9e-aaae-a2591f45987d;" +
            "RedirectUri=http://localhost;";

        var password = Environment.GetEnvironmentVariable("DATAVERSE_PASSWORD");
        if (!string.IsNullOrWhiteSpace(password))
        {
            // Username/password (ROPC). Does NOT work with MFA or conditional access.
            return connection + $"Password={password};LoginPrompt=Never;";
        }

        // Interactive sign-in: supports MFA and conditional access. The persisted
        // token cache means the user completes MFA once, not on every run.
        return connection +
            $"TokenCacheStorePath={TokenCachePath()};" +
            "LoginPrompt=Auto;";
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
