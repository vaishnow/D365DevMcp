using Microsoft.PowerPlatform.Dataverse.Client;

namespace D365DevMcp;

/// <summary>
/// Builds a connected <see cref="ServiceClient"/> from environment configuration.
/// Auth is selectable: set DATAVERSE_CONNECTION_STRING directly, or set
/// DATAVERSE_AUTH_TYPE (ClientSecret | Certificate | OAuth) plus its variables.
/// </summary>
internal static class DataverseConnection
{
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

    public static ServiceClient Create()
    {
        var client = new ServiceClient(BuildConnectionString());
        if (!client.IsReady)
        {
            throw new InvalidOperationException(
                $"Dataverse connection failed: {client.LastError}");
        }
        return client;
    }

    private static string BuildConnectionString()
    {
        var explicitConn = Environment.GetEnvironmentVariable("DATAVERSE_CONNECTION_STRING");
        if (!string.IsNullOrWhiteSpace(explicitConn))
        {
            return explicitConn;
        }

        var url = Require("DATAVERSE_URL");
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

    // Uses Microsoft's sample dev ClientId/RedirectUri for the OAuth flow.
    private static string BuildOAuth(string url)
    {
        var connection =
            $"AuthType=OAuth;Url={url};" +
            $"Username={Require("DATAVERSE_USERNAME")};" +
            "ClientId=51f81489-12ee-4a9e-aaae-a2591f45987d;" +
            "RedirectUri=app://58145B91-0C36-4500-8554-080854F2AC97;";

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
