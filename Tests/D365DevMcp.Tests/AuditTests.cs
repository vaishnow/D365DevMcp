using System.Text.Json;
using D365DevMcp.Tools;
using Microsoft.Crm.Sdk.Messages;
using Microsoft.Xrm.Sdk;
using Xunit;

namespace D365DevMcp.Tests;

public class AuditTests
{
    private static JsonElement Entry(AuditDetail detail, int operation = 2, int maxChars = 500)
    {
        var record = new Entity("audit")
        {
            ["createdon"] = new DateTime(2026, 1, 2, 3, 4, 5, DateTimeKind.Utc),
            ["userid"] = new EntityReference("systemuser", Guid.NewGuid()) { Name = "Ann" },
            ["operation"] = new OptionSetValue(operation),
            ["action"] = new OptionSetValue(operation)
        };
        record.FormattedValues["action"] = "Label";
        detail.AuditRecord = record;
        return JsonDocument.Parse(ToolJson.Json(AuditTools.Entry(detail, maxChars))).RootElement;
    }

    private static AttributeAuditDetail Change(Entity before, Entity after) => new() { OldValue = before, NewValue = after };

    [Fact]
    public void Update_shows_old_and_new_and_leaves_out_the_empty_side()
    {
        var before = new Entity("md_unit") { ["md_type"] = new OptionSetValue(1), ["md_cleared"] = "x" };
        before.FormattedValues["md_type"] = "Flat";
        var after = new Entity("md_unit") { ["md_type"] = new OptionSetValue(2), ["md_set"] = 5 };
        after.FormattedValues["md_type"] = "Shop";

        var entry = Entry(Change(before, after));
        Assert.Equal(("Ann", "Label"), (entry.GetProperty("by").GetString(), entry.GetProperty("action").GetString()));
        var changes = entry.GetProperty("changes");
        Assert.Equal("Flat", changes.GetProperty("md_type").GetProperty("old").GetProperty("label").GetString());
        Assert.Equal("Shop", changes.GetProperty("md_type").GetProperty("new").GetProperty("label").GetString());
        Assert.Equal("""{"old":"x"}""", changes.GetProperty("md_cleared").GetRawText());
        Assert.Equal("""{"new":5}""", changes.GetProperty("md_set").GetRawText());
    }

    [Fact]
    public void Base_amount_is_left_out_only_when_it_changed_identically()
    {
        var changes = Entry(Change(
            new Entity("md_unit") { ["a"] = new Money(45.0000000000m), ["a_base"] = new Money(45.0m), ["b"] = new Money(1), ["b_base"] = new Money(1), ["c_base"] = new Money(1), ["d"] = "x", ["d_base"] = "x" },
            new Entity("md_unit") { ["a"] = new Money(450m), ["a_base"] = new Money(450.00m), ["b"] = new Money(2), ["b_base"] = new Money(3), ["c_base"] = new Money(2), ["d"] = "y", ["d_base"] = "y" }))
            .GetProperty("changes");
        Assert.Equal(["a", "b", "b_base", "c_base", "d", "d_base"], changes.EnumerateObject().Select(p => p.Name));
        Assert.Equal("""{"old":45,"new":450}""", changes.GetProperty("a").GetRawText());
    }

    [Theory]
    [InlineData(1, "new")]
    [InlineData(3, "old")]
    public void Create_and_delete_list_the_values(int operation, string expected)
    {
        var entry = Entry(operation == 1
            ? Change(new Entity("t"), new Entity("t") { ["name"] = "new" })
            : Change(new Entity("t") { ["name"] = "old" }, new Entity("t")), operation);
        Assert.Equal(expected, entry.GetProperty("values").GetProperty("name").GetString());
        Assert.False(entry.TryGetProperty("changes", out _));
    }

    [Fact]
    public void Long_text_is_cut_and_marked() =>
        Assert.Contains("truncated", Entry(Change(new Entity("t"), new Entity("t") { ["d"] = new string('a', 200) }), maxChars: 50)
            .GetProperty("changes").GetProperty("d").GetProperty("new").GetString());

    [Fact]
    public void Share_and_relationship_entries_are_described()
    {
        var share = Entry(new ShareAuditDetail
        {
            Principal = new EntityReference("team", Guid.NewGuid()) { Name = "Sales" },
            OldPrivileges = AccessRights.None,
            NewPrivileges = AccessRights.ReadAccess | AccessRights.WriteAccess
        }).GetProperty("share");
        Assert.Equal("Sales", share.GetProperty("with").GetProperty("name").GetString());
        Assert.Equal("ReadAccess, WriteAccess", share.GetProperty("newRights").GetString());

        var detail = new RelationshipAuditDetail { RelationshipName = "md_a_b" };
        detail.TargetRecords.Add(new EntityReference("md_b", Guid.NewGuid()) { Name = "B1" });
        Assert.Equal("B1", Entry(detail).GetProperty("relationship").GetProperty("records")[0].GetProperty("name").GetString());
    }

    [Fact]
    public void Note_says_why_changes_can_be_missing()
    {
        Assert.Null(AuditTools.Note(true, true, "c", true, empty: false));
        Assert.Null(AuditTools.Note(null, null, null, null, empty: false));
        Assert.Contains("this environment", AuditTools.Note(false, false, "c", false, empty: false));
        Assert.Contains("this table", AuditTools.Note(true, false, null, null, empty: false));
        Assert.Contains("column 'c'", AuditTools.Note(true, true, "c", false, empty: false));
        Assert.Contains("does not prove", AuditTools.Note(true, true, null, null, empty: true));
    }
}
