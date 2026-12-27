using System.ServiceModel;
using System.Text.Json;
using System.Xml.Linq;
using D365DevMcp.Tools;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Metadata;
using Xunit;

namespace D365DevMcp.Tests;

public class ParseEnvironmentsTests
{
    [Fact]
    public void Parses_names_and_urls_case_insensitively()
    {
        var envs = DataverseConnection.ParseEnvironments(" dev = https://a.crm.dynamics.com ; QA=https://b.crm.dynamics.com;", null);
        Assert.Equal(new[] { "dev", "QA" }, envs.Keys);
        Assert.Equal("https://b.crm.dynamics.com", envs["qa"]);
    }

    [Fact]
    public void Unset_falls_back_to_single_default_environment()
    {
        var envs = DataverseConnection.ParseEnvironments(null, "https://x.crm.dynamics.com");
        Assert.Equal("https://x.crm.dynamics.com", Assert.Single(envs).Value);
        Assert.True(envs.ContainsKey("default"));
    }

    [Fact]
    public void Resolve_unknown_environment_lists_configured_names() =>
        Assert.Contains("Configured: dev, qa, prod",
            Assert.Throws<ArgumentException>(() => DataverseConnection.Resolve("typo")).Message);

    [Theory]
    [InlineData("dev")]
    [InlineData("dev=")]
    [InlineData("=https://a.crm.dynamics.com")]
    public void Bad_entry_throws(string raw) =>
        Assert.Throws<InvalidOperationException>(() => DataverseConnection.ParseEnvironments(raw, null));
}

public class ErrorTextTests
{
    [Fact]
    public void Dataverse_fault_shows_code_hint_and_trace_tail_without_stack()
    {
        var fault = new OrganizationServiceFault
        {
            ErrorCode = unchecked((int)0x80040217),
            Message = "Entity 'account' With Id = 1 Does Not Exist",
            TraceText = new string('x', 5000) + "TRACE-END"
        };
        fault.ErrorDetails["ApiOriginalExceptionKey"] = "   at Microsoft.Crm.Something.Stack()";
        fault.ErrorDetails["PluginName"] = "My.Plugin";
        // ServiceClient sometimes wraps the fault; Describe must walk the chain.
        var ex = new InvalidOperationException("wrapper", new FaultException<OrganizationServiceFault>(fault, new FaultReason(fault.Message)));

        var text = ErrorText.Describe(ex, "qa");

        Assert.StartsWith("env 'qa': Entity 'account' With Id = 1 Does Not Exist (0x80040217)", text);
        Assert.Contains("Hint: The record, table or column does not exist", text);
        Assert.Contains("PluginName: My.Plugin", text);
        Assert.DoesNotContain("ApiOriginalExceptionKey", text);
        Assert.Contains("TRACE-END", text);
        Assert.True(text.Length <= 3100, $"length {text.Length}");
    }

    [Fact]
    public void Own_validation_message_passes_through() =>
        Assert.Equal("env 'dev': 'x' is not a valid record GUID.",
            ErrorText.Describe(new ArgumentException("'x' is not a valid record GUID."), "dev"));
}

public class ConvertValueTests
{
    private static JsonElement Json(string json) => JsonDocument.Parse(json).RootElement;

    [Fact]
    public void Integer_accepts_number_or_numeric_string()
    {
        var meta = new IntegerAttributeMetadata { LogicalName = "md_count" };
        Assert.Equal(5, DataTools.ConvertValue(meta, Json("5")));
        Assert.Equal(7, DataTools.ConvertValue(meta, Json("\"7\"")));
    }

    [Fact]
    public void Picklist_and_money_get_sdk_types()
    {
        Assert.Equal(100000001, Assert.IsType<OptionSetValue>(
            DataTools.ConvertValue(new PicklistAttributeMetadata { LogicalName = "md_status" }, Json("100000001"))).Value);
        Assert.Equal(12.5m, Assert.IsType<Money>(
            DataTools.ConvertValue(new MoneyAttributeMetadata { LogicalName = "md_rent" }, Json("12.5"))).Value);
    }

    [Fact]
    public void Single_target_lookup_accepts_bare_guid()
    {
        var id = Guid.NewGuid();
        var reference = Assert.IsType<EntityReference>(DataTools.ConvertValue(
            new LookupAttributeMetadata { LogicalName = "parentaccountid", Targets = ["account"] }, Json($"\"{id}\"")));
        Assert.Equal(("account", id), (reference.LogicalName, reference.Id));
    }

    [Fact]
    public void DateTime_requires_iso_string() =>
        Assert.Throws<ArgumentException>(() =>
            DataTools.ConvertValue(new DateTimeAttributeMetadata { LogicalName = "md_start" }, Json("20260101")));
}

public class PrepareFetchTests
{
    [Fact]
    public void Default_count_is_clamped_and_paging_attributes_applied()
    {
        var fetch = XElement.Parse(DataTools.PrepareFetch(
            "<fetch><entity name='account'/></fetch>", maxRows: 99999, page: 2, pagingCookie: "<cookie page=\"1\"/>"));
        Assert.Equal("5000", fetch.Attribute("count")?.Value);
        Assert.Equal("2", fetch.Attribute("page")?.Value);
        Assert.Equal("<cookie page=\"1\"/>", fetch.Attribute("paging-cookie")?.Value);
    }

    [Fact]
    public void Query_count_is_kept() =>
        Assert.Equal("10", XElement.Parse(DataTools.PrepareFetch(
            "<fetch count='10'><entity name='account'/></fetch>", 50, 1, null)).Attribute("count")?.Value);

    [Theory]
    [InlineData("<fetch top='5'><entity name='account'/></fetch>")]
    [InlineData("<fetch aggregate='true'><entity name='account'/></fetch>")]
    public void Paging_a_top_or_aggregate_query_throws(string query) =>
        Assert.Throws<ArgumentException>(() => DataTools.PrepareFetch(query, 50, 2, null));

    [Fact]
    public void Non_fetch_root_throws() =>
        Assert.Throws<ArgumentException>(() => DataTools.PrepareFetch("<query/>", 50, 1, null));
}

public class SystemJobMessageTests
{
    private const string Header = "Plugin Trace:\r\n\r\n[My.Assembly: My.Plugin]\r\n[0000: My.Plugin: Update of contact]\r\n";

    [Fact]
    public void Error_comes_first_and_own_bracketed_trace_lines_are_kept()
    {
        var (error, trace) = PluginTools.SplitJobMessage(Header + "[INFO] loaded offer\r\n\r\nError Message:\r\n\r\nBoom");
        Assert.Equal("Boom", error);
        Assert.Equal("[INFO] loaded offer", trace);
    }

    [Fact]
    public void Headers_only_means_no_trace() =>
        Assert.Null(PluginTools.SplitJobMessage(Header + "\r\nError Message:\r\nBoom").trace);

    [Fact]
    public void Message_without_marker_is_the_error() =>
        Assert.Equal(("Timeout", (string?)null), PluginTools.SplitJobMessage("Timeout"));
}

