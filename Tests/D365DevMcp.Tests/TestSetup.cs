using System.Runtime.CompilerServices;

namespace D365DevMcp.Tests;

internal static class TestSetup
{
    // DataverseConnection reads DATAVERSE_ENVIRONMENTS once, on first use; set it before any test touches it.
    [ModuleInitializer]
    internal static void Init() =>
        Environment.SetEnvironmentVariable("DATAVERSE_ENVIRONMENTS",
            "dev=https://dev-crm-contoso.crm.dynamics.com;qa=https://qa-crm-contoso.crm.dynamics.com;prod=https://devcontoso.crm.dynamics.com");
}
