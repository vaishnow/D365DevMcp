using D365DevMcp.Tools;
using Xunit;

namespace D365DevMcp.Tests;

public class WriteGuardTests
{
    [Theory]
    [InlineData("dev-crm-contoso.crm.dynamics.com", false)]
    [InlineData("pre-qa-crm.crm.dynamics.com", false)]
    [InlineData("qa-crm-contoso.crm.dynamics.com", false)]
    [InlineData("contoso-uat.crm.dynamics.com", false)]
    [InlineData("preproduction-migration.crm.dynamics.com", true)]
    [InlineData("devcontoso.crm.dynamics.com", true)]       // contains "dev" but not as a token
    [InlineData("developments.crm.dynamics.com", true)]
    [InlineData("orgtest.crm.dynamics.com", true)]
    [InlineData("", true)]
    [InlineData(null, true)]
    public void IsProductionHost_matches_whole_tokens_only(string? host, bool expected) =>
        Assert.Equal(expected, WriteGuard.IsProductionHost(host));

    [Fact]
    public void HostOf_extracts_host_from_url() =>
        Assert.Equal("dev-crm-contoso.crm.dynamics.com", WriteGuard.HostOf("https://dev-crm-contoso.crm.dynamics.com/"));

    [Fact]
    public void Allowlist_permits_only_listed_environments() =>
        WithEnv(new() { ["DATAVERSE_WRITE_ENVIRONMENTS"] = "DEV" }, () =>
        {
            Assert.True(WriteGuard.WritesAllowed("dev", "dev-crm-contoso.crm.dynamics.com"));
            Assert.False(WriteGuard.WritesAllowed("qa", "qa-crm-contoso.crm.dynamics.com"));
        });

    [Fact]
    public void ReadOnly_wins_over_allowlist() =>
        WithEnv(new() { ["DATAVERSE_WRITE_ENVIRONMENTS"] = "dev", ["DATAVERSE_READONLY"] = "true" }, () =>
            Assert.False(WriteGuard.WritesAllowed("dev", "dev-crm-contoso.crm.dynamics.com")));

    [Fact]
    public void Allowlist_with_unknown_name_fails_loudly() =>
        WithEnv(new() { ["DATAVERSE_WRITE_ENVIRONMENTS"] = "dev,typo" }, () =>
        {
            var ex = Assert.Throws<InvalidOperationException>(() => WriteGuard.WritesAllowed("dev", null));
            Assert.Contains("typo", ex.Message);
        });

    [Fact]
    public void Without_allowlist_production_host_is_blocked_unless_allowed()
    {
        WithEnv(new(), () =>
        {
            Assert.True(WriteGuard.WritesAllowed("qa", "qa-crm-contoso.crm.dynamics.com"));
            Assert.False(WriteGuard.WritesAllowed("prod", "devcontoso.crm.dynamics.com"));
        });
        WithEnv(new() { ["DATAVERSE_ALLOW_PROD_WRITES"] = "yes" }, () =>
            Assert.True(WriteGuard.WritesAllowed("prod", "devcontoso.crm.dynamics.com")));
        WithEnv(new() { ["DATAVERSE_PRODUCTION"] = "true" }, () =>
            Assert.False(WriteGuard.WritesAllowed("qa", "qa-crm-contoso.crm.dynamics.com")));
    }

    [Fact]
    public void Ensure_blocks_before_connecting_and_rejects_unguarded_tools()
    {
        // Active is "dev" (first configured); a blocked write must fail without a sign-in attempt.
        WithEnv(new() { ["DATAVERSE_READONLY"] = "true" }, () =>
            Assert.Contains("DATAVERSE_READONLY", Assert.Throws<InvalidOperationException>(
                () => WriteGuard.Ensure("d365_delete_record")).Message));
        WithEnv(new() { ["DATAVERSE_WRITE_ENVIRONMENTS"] = "qa" }, () =>
            Assert.Contains("'dev' is not in DATAVERSE_WRITE_ENVIRONMENTS", Assert.Throws<InvalidOperationException>(
                () => WriteGuard.Ensure("d365_publish")).Message));
        Assert.Contains("missing from WriteGuard.GuardedTools",
            Assert.Throws<InvalidOperationException>(() => WriteGuard.Ensure("d365_fetchxml")).Message);
    }

    [Theory]
    [InlineData("md")]
    [InlineData("md_")]
    public void Required_prefix_accepts_either_form_and_ignores_case(string configured) =>
        WithEnv(new() { ["DATAVERSE_REQUIRED_PREFIX"] = configured }, () =>
        {
            WriteGuard.EnsureSchemaStandards("MD_Status", null);
            Assert.Throws<ArgumentException>(() => WriteGuard.EnsureSchemaStandards("new_Status", null));
            Assert.Throws<ArgumentException>(() => WriteGuard.EnsureSchemaStandards("mdStatus", null));
        });

    [Fact]
    public void Schema_standards_are_off_when_unset() =>
        WithEnv(new(), () => WriteGuard.EnsureSchemaStandards("new_Status", null));

    [Fact]
    public void Schema_tools_enforce_the_configured_standards()
    {
        // READONLY backs this up: if a tool skipped the check, it would be blocked, never sign in or write.
        WithEnv(new() { ["DATAVERSE_READONLY"] = "true", ["DATAVERSE_REQUIRED_PREFIX"] = "md", ["DATAVERSE_REQUIRE_SOLUTION"] = "true" }, () =>
        {
            Assert.Contains("'md_'", Assert.Throws<ArgumentException>(
                () => MetadataTools.CreateColumn("account", "new_X", "X", "String", solution: "Core")).Message);
            Assert.Contains("'md_'", Assert.Throws<ArgumentException>(
                () => OptionSetTools.CreateGlobalOptionSet("new_x", "X", "[]", solution: "Core")).Message);
            Assert.Contains("'solution'", Assert.Throws<ArgumentException>(
                () => MetadataTools.CreateColumn("account", "md_X", "X", "String")).Message);
            Assert.Contains("'solution'", Assert.Throws<ArgumentException>(
                () => OptionSetTools.CreateGlobalOptionSet("md_x", "X", "[]", solution: "Default")).Message);
            Assert.Contains("'solution'", Assert.Throws<ArgumentException>(
                () => OptionSetTools.AddOptionSetValue("dvmc_legacy", "X")).Message);
            // Compliant (and a legacy choice with a solution): passes the standards, stops at READONLY.
            Assert.Throws<InvalidOperationException>(() => MetadataTools.CreateColumn("account", "md_X", "X", "String", solution: "Core"));
            Assert.Throws<InvalidOperationException>(() => OptionSetTools.AddOptionSetValue("dvmc_legacy", "X", solution: "Core"));
        });
    }

    // Guard variables are process-wide; xUnit runs a class's tests sequentially, so set and restore here.
    private static readonly string[] GuardVariables =
        ["DATAVERSE_READONLY", "DATAVERSE_WRITE_ENVIRONMENTS", "DATAVERSE_PRODUCTION", "DATAVERSE_ALLOW_PROD_WRITES", "DATAVERSE_PROD_HEURISTIC",
         "DATAVERSE_REQUIRED_PREFIX", "DATAVERSE_REQUIRE_SOLUTION"];

    private static void WithEnv(Dictionary<string, string> values, Action test)
    {
        var saved = GuardVariables.ToDictionary(v => v, Environment.GetEnvironmentVariable);
        try
        {
            foreach (var name in GuardVariables)
            {
                Environment.SetEnvironmentVariable(name, values.GetValueOrDefault(name));
            }
            test();
        }
        finally
        {
            foreach (var (name, value) in saved)
            {
                Environment.SetEnvironmentVariable(name, value);
            }
        }
    }
}
