using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace D365DevMcp.Tools;

/// <summary>Trims ribbon XML (about 600 KB per table) to what decides a button: command, enable/display rules and actions.</summary>
internal static class RibbonSummary
{
    private const int MaxMatches = 20;
    private const string Undefined = "not defined in this ribbon XML";

    // "Mscrm." with the dot: the ISV prefix "mscrmaddons." is not Microsoft.
    private static readonly Regex MicrosoftCommand = new(
        @"^\s*(Mscrm\.|msdyn|Microsoft\.|MailApp\.|LinkedInExtensions\.|AccessChecker\.|Playbook\.|AIBuilder|loadGuidedHelp$|launchLPLibrary$)",
        RegexOptions.IgnoreCase);

    // Case-sensitive: publisher prefixes are lowercase ("md."), Microsoft's other rule ids are not ("FCB.", "Yammer.").
    private static readonly Regex PublisherRule = new(@"^\s*(?!msdyn|mscrm)[a-z][a-z0-9]{1,11}\.");

    private static readonly Regex LocationInTabId = new(@"\.(Form|HomepageGrid|SubGrid)\.");

    private static readonly HashSet<string> ControlNames = ["Button", "FlyoutAnchor", "SplitButton", "ToggleButton"];

    public static object Summarize(IReadOnlyCollection<XDocument> parts, string? button)
    {
        // Lookups, not dictionaries: real ribbons repeat command ids, and a command and its rules can sit in different parts.
        // Rules come from RuleDefinitions only, because a command's references use the same element name.
        var commands = parts.Descendants("CommandDefinition").ToLookup(Id);
        var ruleDefinitions = parts.Descendants("RuleDefinitions").ToList();
        var enableDefinitions = ruleDefinitions.Elements("EnableRules").Elements("EnableRule").ToLookup(Id);
        var displayDefinitions = ruleDefinitions.Elements("DisplayRules").Elements("DisplayRule").ToLookup(Id);

        var controls = parts.Descendants().Where(IsControl).ToList();
        // shortcut: a Microsoft command where only the action script was replaced is not seen as custom; searching by button finds it.
        var custom = controls.Where(c => !MicrosoftCommand.IsMatch(Command(c))
            || RuleIds(c, "EnableRule").Concat(RuleIds(c, "DisplayRule")).Any(PublisherRule.IsMatch)).ToHashSet();

        var words = (button ?? "").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)
            .Select(Normalize).Where(w => w.Length > 0).ToList();
        var searching = !string.IsNullOrWhiteSpace(button);
        if (searching && words.Count == 0)
        {
            throw new ArgumentException($"button '{button}' has no letters or digits to search for.");
        }

        var matches = searching
            ? controls.Where(c => Matches($"{Id(c)} {Command(c)} {(string?)c.Attribute("LabelText")}"))
                .OrderBy(c => custom.Contains(c) ? 0 : 1).ToList()
            : controls.Where(custom.Contains).ToList();
        var shown = searching ? matches.Take(MaxMatches).ToList() : matches;
        // A menu item also needs its menu's rules to pass, so bring the menu along.
        shown = shown.Concat(shown.Select(Parent).OfType<XElement>()).Distinct().ToList();

        // Commands no attribute points at: the button was removed, or a script runs them.
        var usedCommands = parts.Descendants().Attributes()
            .Where(a => a.Name.LocalName.EndsWith("Command", StringComparison.Ordinal)).Select(a => a.Value).ToHashSet();
        var withoutButton = searching
            ? commands.Select(g => g.Key).Where(id => !usedCommands.Contains(id) && Matches(id)).ToList()
            : [];

        return new
        {
            totalMatches = matches.Count,
            standardButtonsOmitted = searching ? (int?)null : controls.Count - custom.Count,
            controls = shown.Select(c => new
            {
                id = Id(c),
                label = Label(c),
                command = Command(c),
                commandProblem = commands.Contains(Command(c)) ? null : Undefined,
                location = Location(c),
                parentMenu = Parent(c) is { } parent ? Id(parent) : null,
                populatedBy = (string?)c.Attribute("PopulateQueryCommand"),
                enableRules = NullIfEmpty(RuleIds(c, "EnableRule")),
                displayRules = NullIfEmpty(RuleIds(c, "DisplayRule")),
                actions = NullIfEmpty(Definition(c)?.Elements("Actions").Elements().Select(Describe))
            }),
            enableRules = Checks("EnableRule", enableDefinitions),
            displayRules = Checks("DisplayRule", displayDefinitions),
            commandsWithoutButton = NullIfEmpty(withoutButton.Take(MaxMatches)),
            commandsWithoutButtonTotal = withoutButton.Count > MaxMatches ? withoutButton.Count : (int?)null,
            customButtons = searching && matches.Count == 0
                ? NullIfEmpty(custom.Select(c => $"{Id(c)} -> {Command(c)}"))
                : null,
            note = "A button shows only when ALL its enable and display rules pass, and its parentMenu's rules too; the command bar hides a disabled button. "
                + "InvertResult=true reverses a check; Default is the result used when the check cannot be evaluated. Missing rules or actions mean the command has none."
                + (searching ? " On-screen labels are not in the ribbon XML, so the search covers ids. commandsWithoutButton: defined, but no button here uses them (button removed, or run by a script)." : "")
                + " Rule scripts: d365_get_web_resource with the Library and FunctionName, when the Library starts with $webresource: (paths such as /_static/ are Microsoft files). Modern command-bar buttons (appaction records) are not included."
        };

        XElement? Definition(XElement control) => commands[Command(control)].FirstOrDefault();

        IEnumerable<string> RuleIds(XElement control, string kind) =>
            Definition(control)?.Elements(kind + "s").Elements(kind).Select(Id) ?? [];

        Dictionary<string, string[]> Checks(string kind, ILookup<string, XElement> definitions) =>
            shown.SelectMany(c => RuleIds(c, kind)).Distinct().ToDictionary(
                id => id,
                id => definitions[id].FirstOrDefault()?.Elements().Select(Describe).ToArray() ?? [Undefined]);

        bool Matches(string text)
        {
            var normalized = Normalize(text);
            return words.All(w => normalized.Contains(w, StringComparison.Ordinal));
        }
    }

    // Ids stay untrimmed: some real command ids start with a space, and both sides carry it.
    private static string Id(XElement e) => (string?)e.Attribute("Id") ?? "";

    private static string Command(XElement e) => (string?)e.Attribute("Command") ?? "";

    private static bool IsControl(XElement e) => ControlNames.Contains(e.Name.LocalName) && Command(e).Length > 0;

    private static XElement? Parent(XElement control) => control.Ancestors().FirstOrDefault(IsControl);

    private static string? Label(XElement control) =>
        (string?)control.Attribute("LabelText") is { Length: > 0 } label && !label.StartsWith('$') && !label.StartsWith("{!")
            ? label
            : null;

    private static string? Location(XElement control)
    {
        var tab = control.Ancestors("Tab").Select(Id).FirstOrDefault();
        return tab is not null && LocationInTabId.Match(tab) is { Success: true } match ? match.Groups[1].Value : tab;
    }

    /// <summary>One check or action as text, nested groups in parentheses: "OrRule(Or(ValueRule Field=a Value=1); Or(...))".</summary>
    private static string Describe(XElement e)
    {
        var attributes = e.Attributes()
            .Where(a => !(a.Name.LocalName == "InvertResult" && a.Value.Equals("false", StringComparison.OrdinalIgnoreCase)))
            .Select(a => a.Value.Length == 0 || a.Value.Any(char.IsWhiteSpace)
                ? $" {a.Name.LocalName}='{a.Value}'"
                : $" {a.Name.LocalName}={a.Value}");
        var children = e.HasElements ? $"({string.Join("; ", e.Elements().Select(Describe))})" : "";
        return e.Name.LocalName + string.Concat(attributes) + children;
    }

    private static string Normalize(string text) =>
        string.Concat(text.Where(char.IsLetterOrDigit)).ToLowerInvariant();

    private static List<string>? NullIfEmpty(IEnumerable<string>? items) =>
        items?.ToList() is { Count: > 0 } list ? list : null;
}
