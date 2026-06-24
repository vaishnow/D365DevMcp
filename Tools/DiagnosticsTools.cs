using System.ComponentModel;
using System.Text.Json;
using Microsoft.Crm.Sdk.Messages;
using Microsoft.PowerPlatform.Dataverse.Client;
using Microsoft.Xrm.Sdk.Query;
using ModelContextProtocol.Server;
using D365DevMcp;

namespace D365DevMcp.Tools;

[McpServerToolType]
public static class DiagnosticsTools
{
    [McpServerTool(Name = "d365_whoami", ReadOnly = true), Description("Confirm who and where you are connected as before making changes. Returns the signed-in user (id, name, login), the connected environment (org name, url, id), and the current write-guard status (read-only mode, whether the environment looks like production, and whether writes are currently allowed).")]
    public static string WhoAmI(ServiceClient client)
    {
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

        var isProduction = WriteGuard.IsProduction(client);
        return Json(new
        {
            user = new
            {
                id = who.UserId,
                fullName,
                loginName,
                businessUnitId = who.BusinessUnitId
            },
            environment = new
            {
                organizationId = who.OrganizationId,
                friendlyName = client.ConnectedOrgFriendlyName,
                uniqueName = client.ConnectedOrgUniqueName,
                url = client.ConnectedOrgUriActual?.ToString()
            },
            guard = new
            {
                readOnly = WriteGuard.ReadOnly,
                isProduction,
                heuristicEnabled = WriteGuard.HeuristicEnabled,
                prodWritesAllowed = WriteGuard.ProdWritesAllowed,
                writesAllowed = !WriteGuard.ReadOnly && (!isProduction || WriteGuard.ProdWritesAllowed)
            }
        });
    }

    private static string Json(object value) =>
        JsonSerializer.Serialize(value, new JsonSerializerOptions { WriteIndented = true });
}
