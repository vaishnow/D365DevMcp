using System.ComponentModel;
using System.Reflection;
using Microsoft.Crm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Query;
using ModelContextProtocol.Server;
using D365DevMcp;
using static D365DevMcp.ToolJson;

namespace D365DevMcp.Tools;

[McpServerToolType]
public static class DiagnosticsTools
{
    [McpServerTool(Name = "d365_whoami", ReadOnly = true), Description("Confirm who and where you are connected as before making changes. Returns the signed-in user (id, name, login), the connected environment (org name, url, id), and the current write-guard status (read-only mode, whether the environment looks like production, and whether writes are currently allowed), plus the running server build (version, exe path).")]
    public static string WhoAmI()
    {
        var client = DataverseConnection.Current;
        var who = (WhoAmIResponse)client.Execute(new WhoAmIRequest());

        // One cheap retrieve to put a human name on the user id.
        string? fullName = null, loginName = null;
        try
        {
            var user = client.Retrieve("systemuser", who.UserId, new ColumnSet("fullname", "domainname"));
            fullName = user.GetAttributeValue<string>("fullname");
            loginName = user.GetAttributeValue<string>("domainname");
        }
        catch
        {
            // Identity confirmation still works from the ids alone; name is best-effort.
        }

        var env = DataverseConnection.Active;
        var host = client.ConnectedOrgUriActual?.Host;
        return Json(new
        {
            user = new
            {
                id = who.UserId,
                fullName,
                loginName,
                businessUnitId = who.BusinessUnitId,
                // Interactive OAuth only: differing values mean the token cache misses and every start prompts.
                oauthUser = string.IsNullOrWhiteSpace(client.OAuthUserId) ? null : client.OAuthUserId,
                configuredUsername = DataverseConnection.IsInteractiveOAuth
                    ? Environment.GetEnvironmentVariable("DATAVERSE_USERNAME")
                    : null
            },
            environment = new
            {
                name = env,
                organizationId = who.OrganizationId,
                friendlyName = client.ConnectedOrgFriendlyName,
                uniqueName = client.ConnectedOrgUniqueName,
                url = client.ConnectedOrgUriActual?.ToString()
            },
            guard = new
            {
                readOnly = WriteGuard.ReadOnly,
                writeEnvironments = WriteGuard.WriteEnvironments,
                isProduction = WriteGuard.IsProduction(host),
                heuristicEnabled = WriteGuard.HeuristicEnabled,
                prodWritesAllowed = WriteGuard.ProdWritesAllowed,
                writesAllowed = WriteGuard.WritesAllowed(env, host),
                requiredPrefix = WriteGuard.RequiredPrefix,
                solutionRequired = WriteGuard.SolutionRequired
            },
            server = new
            {
                version = typeof(DiagnosticsTools).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion,
                path = Environment.ProcessPath
            }
        });
    }

    [McpServerTool(Name = "d365_list_environments", ReadOnly = true), Description("List the configured Dataverse environments (name, url), which one is active for this session, which are already connected, and which accept writes under the current write guard. Switch with d365_use_environment.")]
    public static string ListEnvironments() =>
        Json(DataverseConnection.Environments.Select(e => new
        {
            name = e.Key,
            url = e.Value,
            active = string.Equals(e.Key, DataverseConnection.Active, StringComparison.OrdinalIgnoreCase),
            connected = DataverseConnection.IsConnected(e.Key),
            writable = WriteGuard.WritesAllowed(e.Key, WriteGuard.HostOf(e.Value))
        }));

    [McpServerTool(Name = "d365_use_environment", Destructive = false, Idempotent = true), Description("Switch this session to another configured Dataverse environment by name (see d365_list_environments). Connects first; on failure the session stays on its current environment. All later d365_* calls in this session use the new environment.")]
    public static string UseEnvironment(
        [Description("Environment name from d365_list_environments, e.g. 'dev' or 'qa'.")] string name)
    {
        var client = DataverseConnection.Use(name);
        return Json(new
        {
            active = DataverseConnection.Active,
            friendlyName = client.ConnectedOrgFriendlyName,
            url = client.ConnectedOrgUriActual?.GetLeftPart(UriPartial.Authority)
        });
    }
}
