using Microsoft.PowerPlatform.Dataverse.Client;

namespace D365DevMcp;

/// <summary>
/// Builds a connected <see cref="ServiceClient"/> from environment configuration.
/// Auth is selectable: set DATAVERSE_CONNECTION_STRING directly, or set
/// DATAVERSE_AUTH_TYPE (ClientSecret | Certificate | OAuth) plus its variables.
/// </summary>
internal static class DataverseConnection
{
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

            // Interactive sign-in. Uses Microsoft's sample dev ClientId/RedirectUri.
            "oauth" =>
                $"AuthType=OAuth;Url={url};" +
                $"Username={Require("DATAVERSE_USERNAME")};" +
                "ClientId=51f81489-12ee-4a9e-aaae-a2591f45987d;" +
                "RedirectUri=app://58145B91-0C36-4500-8554-080854F2AC97;" +
                "LoginPrompt=Auto;",

            _ => throw new InvalidOperationException(
                $"Unknown DATAVERSE_AUTH_TYPE '{authType}'. Use ClientSecret, Certificate, or OAuth.")
        };
    }

    private static string Require(string name) =>
        Environment.GetEnvironmentVariable(name)
        ?? throw new InvalidOperationException($"Missing required environment variable: {name}");
}
