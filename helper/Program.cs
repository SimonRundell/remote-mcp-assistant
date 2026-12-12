using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using Microsoft.Toolkit.Uwp.Notifications;

// Verb-based CLI for COM automation against the signed-in Outlook desktop
// profile. Talks directly to Outlook.Application, so it only ever sees what
// the current Windows user is already signed into - no network call, no
// OAuth, no Exchange sharing-policy limits.
//
// Deliberately does not auto-launch Outlook if it isn't already running:
// CreateInstance on the ProgID would silently start it, which is slow and
// surprising on a background MCP call. Instead this warns via a real Windows
// toast notification and aborts, so the user notices and starts Outlook
// themselves.

const int OlFolderCalendar = 9;
const int OlAppointmentItem = 1;
const int OlMailItem = 0;

if (args.Length == 0)
{
    Console.Error.WriteLine("Usage: OutlookCalendarHelper <list-events|create-event|update-event|delete-event|compose-email> [options]");
    return 1;
}

if (!EnsureOutlookRunning())
{
    return 1;
}

try
{
    var outlookType = Type.GetTypeFromProgID("Outlook.Application")
        ?? throw new InvalidOperationException("Outlook is not installed or not registered as a COM server.");
    dynamic outlook = Activator.CreateInstance(outlookType)!;
    dynamic ns = outlook.GetNamespace("MAPI");

    var verb = args[0];
    var options = ParseOptions(args[1..]);

    object result = verb switch
    {
        "list-events" => ListEvents(ns, options),
        "create-event" => CreateEvent(outlook, options),
        "update-event" => UpdateEvent(ns, options),
        "delete-event" => DeleteEvent(ns, options),
        "compose-email" => ComposeEmailDraft(outlook, options),
        _ => throw new ArgumentException($"Unknown command '{verb}'."),
    };

    Console.WriteLine(JsonSerializer.Serialize(result));
    return 0;
}
catch (Exception ex)
{
    Console.Error.WriteLine(ex.Message);
    return 1;
}

static bool EnsureOutlookRunning()
{
    if (Process.GetProcessesByName("OUTLOOK").Length > 0) return true;

    new ToastContentBuilder()
        .AddText("Outlook Calendar MCP")
        .AddText("Outlook desktop isn't running, so this action can't complete. Start Outlook and try again.")
        .Show();
    Console.Error.WriteLine("Outlook desktop is not running. Start Outlook and retry.");
    return false;
}

static Dictionary<string, string> ParseOptions(string[] rest)
{
    var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    for (var i = 0; i < rest.Length; i++)
    {
        if (!rest[i].StartsWith("--")) continue;
        var key = rest[i][2..];
        var hasValue = i + 1 < rest.Length && !rest[i + 1].StartsWith("--");
        map[key] = hasValue ? rest[++i] : "true";
    }
    return map;
}

static string Require(Dictionary<string, string> options, string key) =>
    options.TryGetValue(key, out var value) ? value : throw new ArgumentException($"Missing required --{key}.");

static DateTime ParseIso(string value) =>
    DateTime.Parse(value, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind);

/// <summary>
/// Formats a DateTime for Outlook's Restrict() filter literals, which are
/// parsed using the machine's current regional (short date) format, not a
/// fixed pattern - a hardcoded "MM/dd/yyyy" silently misreads on a dd/MM
/// locale (and vice versa), matching wildly wrong events.
/// </summary>
static string FormatForOutlookFilter(DateTime value)
{
    var culture = CultureInfo.CurrentCulture;
    return value.ToString(culture.DateTimeFormat.ShortDatePattern + " HH:mm", culture);
}

static object ToEventDto(dynamic item) => new
{
    id = (string)item.EntryID,
    title = (string)item.Subject,
    start = ((DateTime)item.Start).ToString("o"),
    end = ((DateTime)item.End).ToString("o"),
    allDay = (bool)item.AllDayEvent,
    location = (string?)item.Location,
    organizer = (string?)item.Organizer,
};

static object ListEvents(dynamic ns, Dictionary<string, string> options)
{
    var start = ParseIso(Require(options, "start"));
    var end = ParseIso(Require(options, "end"));

    dynamic calendar = ns.GetDefaultFolder(OlFolderCalendar);
    dynamic items = calendar.Items;
    // Outlook's COM model requires Sort() before IncludeRecurrences is set -
    // reversing this order silently yields an empty (non-expanded) collection.
    items.Sort("[Start]");
    items.IncludeRecurrences = true;

    var filterStr = $"[Start] >= '{FormatForOutlookFilter(start)}' AND [Start] <= '{FormatForOutlookFilter(end)}'";
    dynamic restricted = items.Restrict(filterStr);

    var results = new List<object>();
    foreach (dynamic item in restricted)
    {
        try { results.Add(ToEventDto(item)); }
        catch { /* skip items that don't expose the expected properties */ }
    }
    return results;
}

static object CreateEvent(dynamic outlook, Dictionary<string, string> options)
{
    dynamic item = outlook.CreateItem(OlAppointmentItem);
    item.Subject = Require(options, "subject");
    item.Start = ParseIso(Require(options, "start"));

    if (options.ContainsKey("all-day"))
    {
        // Setting AllDayEvent after Start makes Outlook auto-set End to the next
        // midnight; an explicit --end afterward overrides that for multi-day spans.
        item.AllDayEvent = true;
    }
    if (options.TryGetValue("end", out var end)) item.End = ParseIso(end);
    if (options.TryGetValue("location", out var location)) item.Location = location;
    if (options.TryGetValue("body", out var body)) item.Body = body;

    item.Save();
    return ToEventDto(item);
}

static object UpdateEvent(dynamic ns, Dictionary<string, string> options)
{
    var id = Require(options, "id");
    dynamic calendar = ns.GetDefaultFolder(OlFolderCalendar);
    dynamic item = ns.GetItemFromID(id, calendar.StoreID);

    if (options.TryGetValue("subject", out var subject)) item.Subject = subject;
    if (options.TryGetValue("start", out var start)) item.Start = ParseIso(start);
    if (options.TryGetValue("end", out var end)) item.End = ParseIso(end);
    if (options.TryGetValue("location", out var location)) item.Location = location;
    if (options.TryGetValue("body", out var body)) item.Body = body;

    item.Save();
    return ToEventDto(item);
}

static object DeleteEvent(dynamic ns, Dictionary<string, string> options)
{
    var id = Require(options, "id");
    dynamic calendar = ns.GetDefaultFolder(OlFolderCalendar);
    dynamic item = ns.GetItemFromID(id, calendar.StoreID);
    item.Delete();
    return new { deleted = true, id };
}

/// <summary>
/// Always saves to the Outlook Drafts folder - deliberately has no path that
/// calls MailItem.Send(). An MCP tool reachable by a future, possibly
/// unsupervised chat session must not be able to transmit a real email to a
/// real recipient on its own; the human reviews and sends it themselves from
/// Outlook.
/// </summary>
static object ComposeEmailDraft(dynamic outlook, Dictionary<string, string> options)
{
    dynamic mail = outlook.CreateItem(OlMailItem);
    mail.To = Require(options, "to");
    mail.Subject = Require(options, "subject");
    mail.Body = Require(options, "body");
    mail.Save();

    return new { saved = true, to = (string)mail.To, subject = (string)mail.Subject };
}
