using System.Text.Json;
using System.Xml.Linq;
using D365DevMcp.Tools;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Metadata;
using Xunit;

namespace D365DevMcp.Tests;

/// <summary>What the read tools leave out by default, and what they must never leave out.</summary>
public class OutputShapeTests
{
    private static readonly Guid Id = Guid.Parse("11111111-1111-1111-1111-111111111111");
    private static readonly Guid Other = Guid.Parse("22222222-2222-2222-2222-222222222222");

    private static string Json(object value) => ToolJson.Json(value);

    private static Entity Row(string column, object value, string? label = null)
    {
        var row = new Entity("account", Id) { [column] = value };
        if (label is not null)
        {
            row.FormattedValues[column] = label;
        }
        return row;
    }

    private static string Cell(object value, string? label) =>
        JsonDocument.Parse(Json(DataTools.ToDict(Row("c", value, label)))).RootElement.GetProperty("c").GetRawText();

    public static TheoryData<object, string?, string> Cells => new()
    {
        { new OptionSetValue(1), "Active", """{"value":1,"label":"Active"}""" },
        { true, "Yes", "true" },
        { false, "No", "false" },
        { false, "Allow", """{"value":false,"label":"Allow"}""" },
        { true, "No", """{"value":true,"label":"No"}""" }, // relabelled the other way round
        { 1234, "1,234", "1234" },
        { new AliasedValue("account", "c", 37), "37", "37" },
        { new AliasedValue("account", "c", 1), "Quarter 1 FY2023", """{"value":1,"label":"Quarter 1 FY2023"}""" },
        { new Money(5m), "€5.00", """{"value":5,"label":"€5.00"}""" },
        { new DateTime(2026, 4, 27, 14, 22, 0, DateTimeKind.Utc), "4/27/26 6:22 PM", "\"2026-04-27T14:22:00Z\"" },
        { new DateTime(2026, 4, 26, 20, 0, 0, DateTimeKind.Utc), "4/27/2026", """{"value":"2026-04-26T20:00:00Z","label":"4/27/2026"}""" },
        { new DateTime(2026, 4, 27, 21, 5, 0), "4/27/2026 9:05 PM", """{"value":"2026-04-27T21:05:00","label":"4/27/2026 9:05 PM"}""" },
        { new OptionSetValueCollection { new(1), new(2) }, "A; B", """{"value":[1,2],"label":"A; B"}""" },
        { new byte[] { 1, 2, 3 }, null, "\"(3 bytes)\"" },
        { "plain", null, "\"plain\"" }
    };

    [Theory]
    [MemberData(nameof(Cells))]
    public void Label_is_kept_only_where_it_adds_something(object value, string? label, string expected) =>
        Assert.Equal(expected, Cell(value, label));

    [Fact]
    public void Lookup_name_is_not_repeated_as_label() =>
        Assert.Equal($$"""{"id":"{{Other}}","logicalName":"contact","name":"Ann"}""",
            Cell(new EntityReference("contact", Other) { Name = "Ann" }, "Ann"));

    [Fact]
    public void Primary_key_is_not_repeated_and_empty_id_is_dropped()
    {
        Assert.Equal($$"""{"id":"{{Id}}"}""", Json(DataTools.ToDict(Row("accountid", Id))));
        Assert.Equal("""{"n":3}""", Json(DataTools.ToDict(new Entity("account") { ["n"] = new AliasedValue("account", "accountid", 3) })));
        Assert.Equal($$"""{"processid":"{{Guid.Empty}}"}""", Json(DataTools.ToDict(new Entity("account") { ["processid"] = Guid.Empty })));
    }

    [Fact]
    public void Full_keeps_the_original_shape()
    {
        var row = Row("accountid", Id);
        row["donotemail"] = false;
        row.FormattedValues["donotemail"] = "No";
        Assert.Equal($$$"""{"id":"{{{Id}}}","logicalName":"account","accountid":"{{{Id}}}","donotemail":{"value":false,"label":"No"}}""",
            Json(DataTools.ToDict(row, full: true)));
        Assert.Equal(5000, ((string)DataTools.ToDict(Row("c", new string('x', 5000)), full: true)["c"]!).Length);
    }

    [Fact]
    public void Long_text_is_cut_with_its_length()
    {
        var text = Cell(new string('x', 5000), null);
        Assert.InRange(text.Length, 2000, 2100);
        Assert.Contains("5000 characters in total; full=true", text);
    }

    [Fact]
    public void Party_without_a_record_keeps_its_address()
    {
        var parties = new EntityCollection([
            new Entity("activityparty") { ["addressused"] = "a@contoso.com" },
            new Entity("activityparty") { ["partyid"] = new EntityReference("contact", Other) { Name = "Ann" } }]);
        Assert.Equal($$$"""[{"address":"a@contoso.com"},{"party":{"id":"{{{Other}}}","logicalName":"contact","name":"Ann"}}]""", Cell(parties, null));
    }

    [Theory]
    [InlineData("<all-attributes/>", null, "10")]
    [InlineData("", null, "10")]
    [InlineData("<attribute name='name'/>", null, "50")]
    [InlineData("<all-attributes/>", 200, "200")]
    public void Row_default_is_smaller_for_all_columns(string columns, int? maxRows, string expected) =>
        Assert.Equal(expected, XElement.Parse(DataTools.PrepareFetch(
            $"<fetch><entity name='account'>{columns}</entity></fetch>", maxRows, 1, null)).Attribute("count")?.Value);

    [Theory]
    [InlineData(AttributeRequiredLevel.None, "Lookup(account,contact) | Customer")]
    [InlineData(AttributeRequiredLevel.Recommended, "Lookup(account,contact) recommended | Customer")]
    [InlineData(AttributeRequiredLevel.ApplicationRequired, "Lookup(account,contact) required | Customer")]
    [InlineData(AttributeRequiredLevel.SystemRequired, "Lookup(account,contact) system-required | Customer")]
    public void Column_line_keeps_the_exact_required_level(AttributeRequiredLevel level, string expected)
    {
        var label = new LocalizedLabel("Customer", 1033);
        Assert.Equal(expected, MetadataTools.ColumnLine(new LookupAttributeMetadata
        {
            Targets = ["account", "contact"],
            RequiredLevel = new AttributeRequiredLevelManagedProperty(level),
            DisplayName = new Label(label, new[] { label })
        }));
    }

    // The SDK only sets these when it deserializes metadata.
    private static T With<T>(T target, string property, object value)
    {
        typeof(T).GetProperty(property)!.SetValue(target, value);
        return target;
    }

    private static AttributeMetadata BelongsTo(AttributeMetadata a, string parent) => With(a, nameof(a.AttributeOf), parent);

    [Fact]
    public void Table_counts_the_helper_columns_it_leaves_out()
    {
        var table = With(new EntityMetadata { LogicalName = "account" }, nameof(EntityMetadata.Attributes), new[]
        {
            new StringAttributeMetadata { LogicalName = "name" },
            new LookupAttributeMetadata { LogicalName = "ownerid" },
            BelongsTo(new StringAttributeMetadata { LogicalName = "owneridname" }, "ownerid")
        });
        JsonElement Get(string? filter, bool full) => JsonDocument.Parse(Json(MetadataTools.TableResult(table, filter, full))).RootElement;

        var all = Get(null, false);
        Assert.Equal(["name", "ownerid"], all.GetProperty("columns").EnumerateObject().Select(c => c.Name));
        Assert.Equal(1, all.GetProperty("helperColumnsOmitted").GetInt32());
        Assert.Equal(3, all.GetProperty("totalColumns").GetInt32());
        Assert.False(Get("NAME", true).TryGetProperty("helperColumnsOmitted", out _));
        Assert.Equal(["name", "owneridname"], Get("NAME", true).GetProperty("columns").EnumerateArray().Select(c => c.GetProperty("logicalName").GetString()));
    }

    private static OneToManyRelationshipMetadata Link(string schema, string child, string column, string parent, string? childNav = null, bool custom = true) => new()
    {
        SchemaName = schema, ReferencingEntity = child, ReferencingAttribute = column, ReferencedEntity = parent,
        ReferencingEntityNavigationPropertyName = childNav ?? column, ReferencedEntityNavigationPropertyName = schema, IsCustomRelationship = custom
    };

    private static JsonElement Relationships(string table, string? filter = null, bool full = false,
        OneToManyRelationshipMetadata[]? manyToOne = null, OneToManyRelationshipMetadata[]? oneToMany = null, ManyToManyRelationshipMetadata[]? manyToMany = null)
    {
        var e = new EntityMetadata { LogicalName = table };
        With(e, nameof(e.Attributes), new AttributeMetadata[] { new StringAttributeMetadata { LogicalName = "name" } });
        With(e, nameof(e.ManyToOneRelationships), manyToOne ?? []);
        With(e, nameof(e.OneToManyRelationships), oneToMany ?? []);
        With(e, nameof(e.ManyToManyRelationships), manyToMany ?? []);
        var result = JsonDocument.Parse(Json(MetadataTools.TableResult(e, filter, full, relationships: true))).RootElement;
        Assert.False(result.TryGetProperty("columns", out _));
        return result.GetProperty("relationships");
    }

    [Fact]
    public void Relationships_name_both_ends_and_count_the_system_ones()
    {
        OneToManyRelationshipMetadata[] parents = [Link("md_a", "md_unit", "md_ownerid", "account", "md_OwnerId"), Link("lk_createdby", "md_unit", "createdby", "systemuser", custom: false)];
        OneToManyRelationshipMetadata[] children = [Link("md_b", "md_notice", "md_unitid", "md_unit")];

        var links = Relationships("md_unit", manyToOne: parents, oneToMany: children);
        Assert.Equal("""{"md_a":"md_ownerid -> account nav=md_OwnerId"}""", links.GetProperty("manyToOne").GetRawText());
        Assert.Equal("""{"md_b":"md_notice.md_unitid"}""", links.GetProperty("oneToMany").GetRawText());
        Assert.Equal(1, links.GetProperty("systemOmitted").GetInt32());

        Assert.Equal("""{"lk_createdby":"createdby -> systemuser"}""", Relationships("md_unit", "SYSTEMUSER", manyToOne: parents).GetProperty("manyToOne").GetRawText());
        Assert.Equal(2, Relationships("md_unit", full: true, manyToOne: parents).GetProperty("manyToOne").EnumerateObject().Count());
        // The filter searches names, not the words of the line.
        Assert.Equal("{}", Relationships("md_unit", "nav", manyToOne: parents).GetProperty("manyToOne").GetRawText());
    }

    [Theory]
    [InlineData("lead", "account via lead_account(leadid, accountid) nav=leadSide")]
    [InlineData("account", "lead via lead_account(accountid, leadid) nav=accountSide")]
    [InlineData("lead_account", "lead and account via lead_account(leadid, accountid)")]
    public void Many_to_many_is_described_from_the_side_of_the_table(string table, string expected) =>
        Assert.Equal(expected, Relationships(table, manyToMany:
        [
            new()
            {
                SchemaName = "Lead_Account", IntersectEntityName = "lead_account", IsCustomRelationship = true,
                Entity1LogicalName = "lead", Entity1IntersectAttribute = "leadid", Entity1NavigationPropertyName = "leadSide",
                Entity2LogicalName = "account", Entity2IntersectAttribute = "accountid", Entity2NavigationPropertyName = "accountSide"
            }
        ]).GetProperty("manyToMany").GetProperty("Lead_Account").GetString());

    [Theory]
    [InlineData("unit", "lead", 0)] // the table being read is not a match
    [InlineData("lead", "lead", 1)]
    [InlineData("unit", "md_unit", 1)] // linked to itself
    public void Many_to_many_filter_searches_the_other_table(string filter, string other, int expected) =>
        Assert.Equal(expected, Relationships("md_unit", filter, manyToMany:
        [
            new() { SchemaName = "md_a_b", IntersectEntityName = "md_a_b", IsCustomRelationship = true, Entity1LogicalName = "md_unit", Entity2LogicalName = other }
        ]).GetProperty("manyToMany").EnumerateObject().Count());

    [Fact]
    public void Relationships_over_the_limit_are_counted()
    {
        var links = Relationships("systemuser", oneToMany: Enumerable.Range(0, 205).Select(i => Link($"md_{i:000}", "md_x", "md_userid", "systemuser")).ToArray());
        Assert.Equal(200, links.GetProperty("oneToMany").EnumerateObject().Count());
        Assert.StartsWith("5 ", links.GetProperty("overLimitOmitted").GetString());
    }

    [Fact]
    public void Alternate_keys_show_columns_and_status_only_when_there_are_any()
    {
        var table = With(new EntityMetadata { LogicalName = "account" }, nameof(EntityMetadata.Attributes), Array.Empty<AttributeMetadata>());
        Assert.False(JsonDocument.Parse(Json(MetadataTools.TableResult(table, null, false))).RootElement.TryGetProperty("keys", out _));

        var key = With(new EntityKeyMetadata { LogicalName = "md_key", KeyAttributes = ["name", "telephone1"] }, nameof(EntityKeyMetadata.EntityKeyIndexStatus), EntityKeyIndexStatus.Failed);
        With(table, nameof(EntityMetadata.Keys), new[] { key });
        Assert.Equal("""{"md_key":"name, telephone1 | Failed"}""", JsonDocument.Parse(Json(MetadataTools.TableResult(table, null, false))).RootElement.GetProperty("keys").GetRawText());
    }

    [Fact]
    public void Image_columns_are_not_helper_columns()
    {
        Assert.True(MetadataTools.IsHelper(BelongsTo(new StringAttributeMetadata(), "ownerid")));
        Assert.False(MetadataTools.IsHelper(BelongsTo(new ImageAttributeMetadata(), "md_photoid")));
        Assert.False(MetadataTools.IsHelper(new StringAttributeMetadata()));
    }

    private static readonly Entity[] Solutions =
    [
        new("solution") { ["uniquename"] = "Leasing", ["friendlyname"] = "Leasing", ["version"] = "1.0", ["ismanaged"] = false },
        new("solution") { ["uniquename"] = "msdyn_x", ["friendlyname"] = "Leasing base", ["version"] = "2.0", ["ismanaged"] = true }
    ];

    [Theory]
    [InlineData(null, null, 1, true)]
    [InlineData(null, false, 2, false)]
    [InlineData("leasing", null, 2, false)]
    [InlineData("leasing", true, 1, true)]
    public void Managed_solutions_are_left_out_only_with_a_count(string? filter, bool? unmanagedOnly, int count, bool omitted)
    {
        var json = JsonDocument.Parse(Json(SolutionTools.SolutionList("dev", Solutions, filter, unmanagedOnly))).RootElement;
        Assert.Equal(count, json.GetProperty("count").GetInt32());
        Assert.Equal(omitted, json.TryGetProperty("managedOmitted", out _));
        Assert.Equal("""{"uniqueName":"Leasing","version":"1.0"}""", json.GetProperty("solutions")[0].GetRawText());
    }

    private static Entity Job(string message, Guid step) => new("asyncoperation", Guid.NewGuid())
    {
        ["name"] = "Sync", ["message"] = message, ["owningextensionid"] = new EntityReference("sdkmessageprocessingstep", step)
    };

    [Fact]
    public void Jobs_merge_only_when_step_and_uncut_error_match()
    {
        var longText = new string('x', 300);
        var groups = PluginTools.JobGroups(
            [Job(longText + "a", Id), Job("boom", Id), Job("boom", Id), Job("boom", Other), Job(longText + "b", Id)], maxChars: 200);
        var json = JsonDocument.Parse(Json(groups)).RootElement;
        Assert.Equal([2, 1, 1, 1], json.EnumerateArray().Select(g => g.GetProperty("count").GetInt32()));
        Assert.Equal(2, json[0].GetProperty("jobs").GetArrayLength());
    }

    [Fact]
    public void Repeated_exception_points_to_the_log_that_shows_it()
    {
        var error = new string('e', 300);
        Entity Log(Guid chain, int depth, string text) => new("plugintracelog")
        {
            ["correlationid"] = chain, ["depth"] = depth, ["exceptiondetails"] = text
        };
        var chains = PluginTools.TraceChains([Log(Id, 2, error), Log(Id, 1, error), Log(Other, 1, error + "!"), Log(Other, 2, "short"), Log(Other, 3, "short")], 200);
        var logs = JsonDocument.Parse(Json(chains)).RootElement.EnumerateArray().SelectMany(c => c.GetProperty("logs").EnumerateArray()).ToList();
        Assert.Equal([1, 2, 3, 4, 5], logs.Select(l => l.GetProperty("log").GetInt32()));
        Assert.Equal(1, logs[0].GetProperty("depth").GetInt32());
        var shown = logs.Select(l => l.GetProperty("exception").GetString()!).ToList();
        Assert.StartsWith("eee", shown[0]);
        Assert.Equal("same as log 1", shown[1]);
        Assert.StartsWith("eee", shown[2]); // differs only after the cut
        Assert.Equal("short", shown[4]);
    }

    [Fact]
    public void Repeated_message_block_is_tracked_apart_from_exceptions()
    {
        var text = new string('t', 150);
        var chains = PluginTools.TraceChains(
            [new Entity("plugintracelog") { ["exceptiondetails"] = text, ["messageblock"] = text }, new Entity("plugintracelog") { ["messageblock"] = text }], 200);
        var logs = JsonDocument.Parse(Json(chains)).RootElement[0].GetProperty("logs");
        Assert.Equal(text, logs[0].GetProperty("messageBlock").GetString());
        Assert.Equal("same as log 1", logs[1].GetProperty("messageBlock").GetString());
    }

    private static Entity Step(string assembly, string version, string type, string? name = null, int deployment = 0, int state = 0)
    {
        AliasedValue Linked(string value) => new("x", "x", value);
        var step = new Entity("sdkmessageprocessingstep", Guid.NewGuid())
        {
            ["name"] = name ?? $"{type}: Update of contact",
            ["m.name"] = Linked("Update"), ["f.primaryobjecttypecode"] = Linked("contact"),
            ["t.typename"] = Linked(type), ["t.assemblyname"] = Linked(assembly), ["t.version"] = Linked(version),
            ["stage"] = new OptionSetValue(40), ["statecode"] = new OptionSetValue(state),
            ["supporteddeployment"] = new OptionSetValue(deployment)
        };
        step.FormattedValues["supporteddeployment"] = deployment == 0 ? "Serveur" : "Les deux";
        return step;
    }

    private static List<JsonElement> Steps(out Dictionary<string, string?> assemblies, params Entity[] steps)
    {
        (assemblies, var rows) = PluginTools.StepRows(steps, []);
        return [.. JsonDocument.Parse(Json(rows)).RootElement.EnumerateArray()];
    }

    [Fact]
    public void Step_defaults_are_left_out_and_exceptions_kept()
    {
        var rows = Steps(out var assemblies, Step("Md", "1.0", "Md.A"), Step("Md", "1.0", "Md.B", "Custom name", deployment: 2, state: 1));
        Assert.Equal("1.0", assemblies["Md"]);
        Assert.All(["step", "assembly", "version", "enabled", "deployment"], p => Assert.False(rows[0].TryGetProperty(p, out _), p));
        Assert.Equal("Custom name", rows[1].GetProperty("step").GetString());
        Assert.False(rows[1].GetProperty("enabled").GetBoolean());
        Assert.Equal("Les deux", rows[1].GetProperty("deployment").GetString());
    }

    [Fact]
    public void Steps_name_their_assembly_when_the_type_does_not_settle_it()
    {
        var rows = Steps(out var assemblies,
            Step("Md", "1.0", "Md.A"), Step("Md", "2.0", "Md.A"), Step("X", "1.0", "X.Sales.Foo"), Step("X.Sales", "1.0", "X.Sales.Bar"), Step("Z", "1.0", "Other.Foo"));
        Assert.Equal(["X", "X.Sales", "Z"], assemblies.Keys);
        Assert.Equal(["Md", "Md", "X", "X.Sales", "Z"], rows.Select(r => r.GetProperty("assembly").GetString()));
        Assert.Equal(["1.0", "2.0"], rows.Take(2).Select(r => r.GetProperty("version").GetString()));
    }

    [Fact]
    public void Image_line_uses_the_alias()
    {
        var image = new Entity("sdkmessageprocessingstepimage") { ["name"] = "account", ["entityalias"] = "a", ["attributes"] = "name" };
        image.FormattedValues["imagetype"] = "PreImage";
        Assert.Equal("PreImage a (name: account): name", PluginTools.ImageLine(image));
        image["name"] = "a";
        image.Attributes.Remove("attributes");
        Assert.Equal("PreImage a: all", PluginTools.ImageLine(image));
    }

    [Theory]
    [InlineData("statuscode", true)]
    [InlineData("md_price, md_type", true)]
    [InlineData(null, true)]
    [InlineData("", true)]
    [InlineData("md_type,md_unitid", true)] // the primary key is part of every update
    [InlineData("md_priceperuom,xmd_price", false)]
    public void Step_fires_on_the_exact_column_or_without_filter(string? filtering, bool fires) =>
        Assert.Equal(fires, PluginTools.FiresOn(filtering, filtering == "statuscode" ? "statuscode" : "md_price", "md_unitid"));

    [Theory]
    [InlineData("2026-01-02T14:05Z", 14)]
    [InlineData("2026-01-02 14:05", 14)]
    [InlineData("2026-01-02T09:05-05:00", 14)]
    public void Start_time_is_utc_unless_it_has_an_offset(string since, int hour)
    {
        var start = PluginTools.StartTime(since, 60);
        Assert.Equal(new DateTime(2026, 1, 2, hour, 5, 0), start);
        Assert.Equal(DateTimeKind.Utc, start.Kind);
    }

    [Theory]
    [InlineData("05/06/2026")]
    [InlineData("yesterday")]
    [InlineData("2999-01-01")]
    public void Unclear_or_future_start_time_is_rejected(string since) =>
        Assert.Throws<ArgumentException>(() => PluginTools.StartTime(since, 60));

    [Fact]
    public void Start_time_defaults_to_minutes_ago()
    {
        var start = PluginTools.StartTime(" ", 60);
        Assert.InRange(DateTime.UtcNow - start, TimeSpan.FromMinutes(60), TimeSpan.FromMinutes(61));
    }
}
