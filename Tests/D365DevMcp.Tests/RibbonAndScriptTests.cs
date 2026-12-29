using System.Text.Json;
using System.Xml.Linq;
using D365DevMcp.Tools;
using Xunit;

namespace D365DevMcp.Tests;

public class RibbonSummaryTests
{
    // Shaped like the real exports: repeated command ids, a leading space in an id, commands and rules in different parts.
    private static readonly XDocument Ui = XDocument.Parse("""
        <RibbonDefinitions><RibbonDefinition><UI><Ribbon><Tabs>
          <Tab Id="Mscrm.Form.account.MainTab" Command="Mscrm.Form.Tab">
            <Button Id="md.account.SendforApproval.Button" Command=" md.account.Send.Command" LabelText="$LocLabels:x" />
            <FlyoutAnchor Id="Mscrm.Form.account.Menu" Command="Mscrm.Menu" LabelText="Menu label" PopulateQueryCommand="Mscrm.Fill">
              <Button Id="Mscrm.Form.account.MenuItem" Command="Mscrm.MenuItem" />
            </FlyoutAnchor>
          </Tab>
          <Tab Id="Mscrm.HomepageGrid.account.MainTab" Command="Mscrm.Grid.Tab">
            <Button Id="Mscrm.HomepageGrid.account.Edit" Command="Mscrm.EditSelectedRecord" />
            <Button Id="Mscrm.HomepageGrid.account.Lost" Command="Mscrm.Lost" />
          </Tab>
        </Tabs></Ribbon></UI></RibbonDefinition></RibbonDefinitions>
        """);

    private static readonly XDocument Commands = XDocument.Parse("""
        <RibbonDefinitions><RibbonDefinition>
          <CommandDefinitions>
            <CommandDefinition Id=" md.account.Send.Command">
              <EnableRules><EnableRule Id="md.Saved" /><EnableRule Id="Mscrm.Gone" /></EnableRules>
              <DisplayRules />
              <Actions><JavaScriptFunction Library="$webresource:md_/a.js" FunctionName="A.send"><CrmParameter Value="PrimaryControl" /></JavaScriptFunction></Actions>
            </CommandDefinition>
            <CommandDefinition Id="Mscrm.Menu"><DisplayRules><DisplayRule Id="Mscrm.CanMenu" /></DisplayRules></CommandDefinition>
            <CommandDefinition Id="Mscrm.Menu"><DisplayRules><DisplayRule Id="Mscrm.CanMenu" /></DisplayRules></CommandDefinition>
            <CommandDefinition Id="Mscrm.Fill" />
            <CommandDefinition Id="Mscrm.MenuItem" />
            <CommandDefinition Id="Mscrm.EditSelectedRecord"><EnableRules><EnableRule Id="md.HideEdit" /></EnableRules></CommandDefinition>
            <CommandDefinition Id="Mscrm.Form.Deactivate"><EnableRules><EnableRule Id="md.HideEdit" /></EnableRules></CommandDefinition>
          </CommandDefinitions>
          <RuleDefinitions>
            <DisplayRules><DisplayRule Id="Mscrm.CanMenu"><FormStateRule State="Existing" InvertResult="false" /></DisplayRule></DisplayRules>
            <EnableRules>
              <EnableRule Id="md.Saved"><OrRule><Or><ValueRule Field="statuscode" Value="1" /></Or><Or><ValueRule Field="statuscode" Value="2" InvertResult="true" /></Or></OrRule></EnableRule>
              <EnableRule Id="md.HideEdit"><CustomRule FunctionName="A.hide" Library="$webresource:md_/a.js" Default="false" /></EnableRule>
            </EnableRules>
          </RuleDefinitions>
        </RibbonDefinition></RibbonDefinitions>
        """);

    private static JsonElement Summarize(string? button) =>
        JsonDocument.Parse(ToolJson.Json(RibbonSummary.Summarize([Ui, Commands], button))).RootElement;

    private static string[] Ids(JsonElement result) =>
        result.GetProperty("controls").EnumerateArray().Select(c => c.GetProperty("id").GetString()!).ToArray();

    [Fact]
    public void Button_is_traced_across_parts_to_its_checks_and_actions()
    {
        var result = Summarize("Send for Approval");
        var control = Assert.Single(result.GetProperty("controls").EnumerateArray());
        Assert.Equal(" md.account.Send.Command", control.GetProperty("command").GetString());
        Assert.False(control.TryGetProperty("commandProblem", out _));
        Assert.False(control.TryGetProperty("label", out _));
        Assert.Equal("Form", control.GetProperty("location").GetString());
        Assert.Equal("JavaScriptFunction Library=$webresource:md_/a.js FunctionName=A.send(CrmParameter Value=PrimaryControl)",
            control.GetProperty("actions")[0].GetString());
        var rules = result.GetProperty("enableRules");
        Assert.Equal("OrRule(Or(ValueRule Field=statuscode Value=1); Or(ValueRule Field=statuscode Value=2 InvertResult=true))",
            rules.GetProperty("md.Saved")[0].GetString());
        Assert.Equal("not defined in this ribbon XML", rules.GetProperty("Mscrm.Gone")[0].GetString());
    }

    [Fact]
    public void Default_lists_own_buttons_and_standard_ones_with_own_rules_only()
    {
        var result = Summarize(null);
        Assert.Equal(["md.account.SendforApproval.Button", "Mscrm.HomepageGrid.account.Edit"], Ids(result));
        Assert.Equal(3, result.GetProperty("standardButtonsOmitted").GetInt32());
    }

    [Fact]
    public void Menu_item_brings_its_menu_and_the_menus_rules()
    {
        var result = Summarize("menu item");
        Assert.Equal(["Mscrm.Form.account.MenuItem", "Mscrm.Form.account.Menu"], Ids(result));
        Assert.Equal(1, result.GetProperty("totalMatches").GetInt32());
        Assert.Equal("Mscrm.Form.account.Menu", result.GetProperty("controls")[0].GetProperty("parentMenu").GetString());
        Assert.Equal("Menu label", result.GetProperty("controls")[1].GetProperty("label").GetString());
        Assert.Equal("Mscrm.Fill", result.GetProperty("controls")[1].GetProperty("populatedBy").GetString());
        Assert.Equal("FormStateRule State=Existing", result.GetProperty("displayRules").GetProperty("Mscrm.CanMenu")[0].GetString());
    }

    [Fact]
    public void Removed_button_shows_as_command_without_button_and_offers_own_buttons()
    {
        var result = Summarize("Deactivate");
        Assert.Empty(Ids(result));
        Assert.Equal("Mscrm.Form.Deactivate", Assert.Single(result.GetProperty("commandsWithoutButton").EnumerateArray()).GetString());
        Assert.Equal(2, result.GetProperty("customButtons").GetArrayLength());
    }

    [Fact]
    public void Own_buttons_come_first_and_an_undefined_command_is_reported()
    {
        var result = Summarize("account");
        Assert.Equal("md.account.SendforApproval.Button", Ids(result)[0]);
        Assert.Equal("Mscrm.HomepageGrid.account.Edit", Ids(result)[1]);
        Assert.Equal("not defined in this ribbon XML",
            result.GetProperty("controls").EnumerateArray().Single(c => c.GetProperty("command").GetString() == "Mscrm.Lost")
                .GetProperty("commandProblem").GetString());
    }

    [Fact]
    public void Search_without_letters_or_digits_throws() =>
        Assert.Throws<ArgumentException>(() => RibbonSummary.Summarize([Ui, Commands], "..."));
}

public class WebResourceTextTests
{
    private static readonly string[] Script =
    [
        "if (CommonFunctions.isLeasingApp()) { go(); }",
        "CommonFunctions.isLeasingApp = async function () {",
        "    if (x) { return true; }",
        "};",
        "function other(a) { return a; }",
        "var o = { third: (a) => { return a; } };"
    ];

    private static JsonElement Find(string[] lines, string find, int maxLines = 60) =>
        JsonDocument.Parse(ToolJson.Json(WebResourceTools.Find(lines, find, maxLines))).RootElement;

    [Theory]
    [InlineData("CommonFunctions.isLeasingApp", 2, 4)]
    [InlineData("Some.Namespace.other", 5, 5)]
    [InlineData("third", 6, 6)]
    public void Definition_is_found_with_its_whole_body(string find, int start, int end)
    {
        var definition = Assert.Single(Find(Script, find).GetProperty("definitions").EnumerateArray());
        Assert.Equal((start, end), (definition.GetProperty("startLine").GetInt32(), definition.GetProperty("endLine").GetInt32()));
        Assert.False(definition.TryGetProperty("truncated", out _));
    }

    [Theory]
    [InlineData("var f = function (ctx, opts = {}) {\n  return 1;\n};\nnext();", 3)]
    [InlineData("function f({ id, name }, list = []) {\n  return id;\n}\nnext();", 3)]
    [InlineData("var f = (ctx) => ctx.type() === 2;\nvar g = function () { return 1; };", 1)]
    [InlineData("var o = {\n f: c => ({ a: c }),\n g: function () { return 1; } };", 2)]
    [InlineData("var f = c => c.x", 1)]
    public void Body_ends_with_its_own_function(string script, int end)
    {
        var definition = Find(script.Split('\n'), "f").GetProperty("definitions")[0];
        Assert.Equal(end, definition.GetProperty("endLine").GetInt32());
        Assert.False(definition.TryGetProperty("truncated", out _));
    }

    [Fact]
    public void Minified_function_is_complete_or_marked_truncated()
    {
        string[] line = [$"{new string('x', 5000)};function target(){{{new string('a', 2000)}}};more()"];
        var whole = Find(line, "target").GetProperty("definitions")[0];
        Assert.EndsWith("aaa}", whole.GetProperty("text").GetString());
        Assert.False(whole.TryGetProperty("truncated", out _));
        Assert.True(Find(line, "target", maxLines: 5).GetProperty("definitions")[0].GetProperty("truncated").GetBoolean());
    }

    [Fact]
    public void Calls_are_listed_apart_from_the_definition() =>
        Assert.StartsWith("1: if", Assert.Single(
            Find(Script, "CommonFunctions.isLeasingApp").GetProperty("otherMatches").EnumerateArray()).GetString());

    [Fact]
    public void Long_function_is_marked_truncated() =>
        Assert.True(Find(Script, "isLeasingApp", maxLines: 2).GetProperty("definitions")[0].GetProperty("truncated").GetBoolean());

    [Fact]
    public void Minified_line_is_cut_around_the_match()
    {
        var line = new string('x', 5000) + ";function target(){return 1}" + new string('y', 5000);
        var text = Find([line], "target").GetProperty("definitions")[0].GetProperty("text").GetString()!;
        Assert.Contains("function target(){return 1}", text);
        Assert.True(text.Length < 450);
    }

    [Fact]
    public void Text_that_is_not_a_name_is_searched_literally()
    {
        Assert.StartsWith("3:", Find(Script, "return true;").GetProperty("otherMatches")[0].GetString());
        Assert.Contains("does not occur", Find(Script, "missing()").GetProperty("note").GetString());
    }

    [Fact]
    public void Window_returns_the_lines_and_rejects_a_start_outside_the_file()
    {
        var window = JsonDocument.Parse(ToolJson.Json(WebResourceTools.Window(Script, 4, 60))).RootElement;
        Assert.Equal((4, 6), (window.GetProperty("startLine").GetInt32(), window.GetProperty("endLine").GetInt32()));
        Assert.Throws<ArgumentException>(() => WebResourceTools.Window(Script, 7, 60));
    }

    private static JsonElement Compare(string deployed, string local, int maxLines = 60) =>
        JsonDocument.Parse(ToolJson.Json(WebResourceTools.Compare(deployed.Split('\n'), local.Split('\n'), maxLines))).RootElement;

    [Theory]
    [InlineData("a\nb", "a\nb\n\n", true)]
    [InlineData("a\nb", "a\nb ", false)]
    [InlineData("", "", true)]
    public void Compare_ignores_only_blank_lines_at_the_end(string deployed, string local, bool equal) =>
        Assert.Equal(equal, Compare(deployed, local).GetProperty("equal").GetBoolean());

    [Theory]
    [InlineData("a\nb\nc", "a\nX\nSECRET\nc", 2, "b", 2)]
    [InlineData("a\nc", "a\nSECRET\nc", 2, "", 1)]
    [InlineData("a\na\na", "a\na", 3, "a", 0)]
    [InlineData("a", "", 1, "a", 0)]
    public void Compare_shows_the_deployed_part_and_only_the_line_range_of_the_local_file(
        string deployed, string local, int startLine, string deployedText, int localLines)
    {
        var result = Compare(deployed, local);
        Assert.Equal((startLine, localLines),
            (result.GetProperty("local").GetProperty("startLine").GetInt32(), result.GetProperty("local").GetProperty("lineCount").GetInt32()));
        Assert.Equal(deployedText, result.GetProperty("deployed").GetProperty("text").GetString());
        Assert.DoesNotContain("SECRET", result.GetRawText());
    }

    [Fact]
    public void Compare_marks_cut_ranges_and_shows_the_difference_in_a_long_line()
    {
        Assert.True(Compare("a\nb\nc", "x\ny\nz", maxLines: 2).GetProperty("deployed").GetProperty("truncated").GetBoolean());
        var same = new string('x', 5000);
        Assert.Contains("OLD", Compare($"{same}OLD{same}", $"{same}NEW{same}").GetProperty("deployed").GetProperty("text").GetString());
    }

    [Theory]
    [InlineData(@"scripts\common.js", "full local path")]
    [InlineData(@"\\server\share\common.js", "full local path")]
    [InlineData(@"/\server\share\common.js", "full local path")]
    [InlineData(@"\\?\UNC\server\share\common.js", "full local path")]
    [InlineData(@"\??\UNC\server\share\common.js", "full local path")]
    [InlineData(@"C:\does-not-exist-7f3a\common.js", "does not exist")]
    public void Compare_file_must_exist_on_a_local_drive(string path, string reason) =>
        Assert.Contains(reason, Assert.Throws<ArgumentException>(() => WebResourceTools.CheckLocalFile(path)).Message);

    [Fact]
    public void Existing_local_file_is_accepted()
    {
        var path = typeof(WebResourceTextTests).Assembly.Location;
        Assert.Equal(path, WebResourceTools.CheckLocalFile(path));
    }
}
