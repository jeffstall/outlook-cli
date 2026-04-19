/// <summary>
/// Output formatting — multi-format rendering and dispatch.
///
/// FORMAT TYPE SYSTEM: The output layer uses entity types (mailList, mailDetail,
/// eventList, etc.) to select the appropriate renderer function. Each format
/// (text, json, markdown, html) implements the same entity types.
///
/// FORMAT SELECTION: The user controls output format via:
///   --format &lt;text|json|markdown|md|html&gt;  (explicit format)
///   --json                                    (shorthand for --format json)
///   default: text
///
/// FILE OUTPUT: When --output &lt;file&gt; is specified, rendered content is written
/// to the file instead of stdout.
///
/// All public format methods return strings (not void) — they do NOT call Console.Write.
/// This enables the render dispatcher to route output to files, pipes, or stdout.
///
/// BACKWARD COMPATIBILITY with Node.js: The same entity type names and format names
/// are used, so output is comparable between implementations.
/// </summary>

using System.Net;
using System.Text;
using System.Text.Json;

namespace Microsoft.M365Tool.Cli.Output;

public static class OutputFormatter
{
    // ── Utility functions ──

    /// <summary>
    /// Truncate a string to maxLen, adding an ellipsis character if truncated.
    /// Returns empty string for null to simplify caller code.
    /// </summary>
    private static string Truncate(string? str, int maxLen)
    {
        if (string.IsNullOrEmpty(str)) return "";
        if (str.Length <= maxLen) return str;
        return str[..(maxLen - 1)] + "…";
    }

    /// <summary>
    /// Build a fixed-width row by padding/truncating each column to its declared width.
    /// Columns are separated by a single space.
    /// </summary>
    private static string PadColumns(params (string Text, int Width)[] columns)
    {
        var sb = new StringBuilder();
        for (int i = 0; i < columns.Length; i++)
        {
            if (i > 0) sb.Append(' ');
            var (text, width) = columns[i];
            text ??= "";
            if (text.Length >= width)
                sb.Append(text[..width]);
            else
                sb.Append(text).Append(' ', width - text.Length);
        }
        return sb.ToString();
    }

    /// <summary>
    /// Smart date formatting: shows time-only for today's dates (saves column width),
    /// full date for older messages. This matches how Outlook desktop displays dates.
    /// </summary>
    private static string FormatDate(string? isoString)
    {
        if (string.IsNullOrEmpty(isoString)) return "";
        try
        {
            var d = DateTime.Parse(isoString);
            return d.Date == DateTime.Today
                ? d.ToString("HH:mm")
                : d.ToString("MMM d, yyyy");
        }
        catch { return isoString; }
    }

    private static string FormatDateTime(string? isoString)
    {
        if (string.IsNullOrEmpty(isoString)) return "";
        try { return DateTime.Parse(isoString).ToString("ddd, MMM d, yyyy HH:mm"); }
        catch { return isoString; }
    }

    private static string FormatTime(string? isoString)
    {
        if (string.IsNullOrEmpty(isoString)) return "";
        try { return DateTime.Parse(isoString).ToString("HH:mm"); }
        catch { return isoString; }
    }

    // ── Helper to read JSON properties safely ──

    private static string GetStr(JsonElement el, string prop, string fallback = "")
    {
        if (el.TryGetProperty(prop, out var val) && val.ValueKind == JsonValueKind.String)
            return val.GetString() ?? fallback;
        return fallback;
    }

    private static bool GetBool(JsonElement el, string prop, bool fallback = false)
    {
        if (el.TryGetProperty(prop, out var val))
        {
            if (val.ValueKind == JsonValueKind.True) return true;
            if (val.ValueKind == JsonValueKind.False) return false;
        }
        return fallback;
    }

    private static int GetInt(JsonElement el, string prop, int fallback = 0)
    {
        if (el.TryGetProperty(prop, out var val) && val.TryGetInt32(out var i)) return i;
        return fallback;
    }

    private static string GetFromAddress(JsonElement msg)
    {
        if (msg.TryGetProperty("from", out var from) &&
            from.TryGetProperty("emailAddress", out var addr))
        {
            return GetStr(addr, "name", GetStr(addr, "address", "(unknown)"));
        }
        return "(unknown)";
    }

    private static string GetFromEmail(JsonElement msg)
    {
        if (msg.TryGetProperty("from", out var from) &&
            from.TryGetProperty("emailAddress", out var addr))
        {
            return GetStr(addr, "address", "");
        }
        return "";
    }

    private static string GetFromName(JsonElement msg)
    {
        if (msg.TryGetProperty("from", out var from) &&
            from.TryGetProperty("emailAddress", out var addr))
        {
            return GetStr(addr, "name", "");
        }
        return "";
    }

    // ══════════════════════════════════════════════════════
    //  TEXT FORMAT
    // ══════════════════════════════════════════════════════

    // ── Entity renderers (return strings) ──

    public static class TextFormatter
    {
        public static string MailList(JsonElement messages)
        {
            if (messages.ValueKind != JsonValueKind.Array || messages.GetArrayLength() == 0)
                return "No messages found.";

            var lines = new List<string> { "" };
            lines.Add(PadColumns(
                ("#", 4), ("  ", 2), ("From", 30), ("Subject", 55), ("Date", 16)));
            lines.Add(new string('─', 112));

            var index = 1;
            foreach (var msg in messages.EnumerateArray())
            {
                var isRead = GetBool(msg, "isRead");
                var readMarker = isRead ? "  " : "●";
                var flagStatus = "";
                if (msg.TryGetProperty("flag", out var flag))
                    flagStatus = GetStr(flag, "flagStatus");
                var flagMarker = flagStatus == "flagged" ? "⚑" : " ";
                var from = Truncate(GetFromAddress(msg), 28);
                var subject = Truncate(GetStr(msg, "subject", "(no subject)"), 53);
                var date = FormatDate(GetStr(msg, "receivedDateTime"));

                lines.Add(PadColumns(
                ($"{index}", 4), ($"{readMarker}{flagMarker}", 2), (from, 30), (subject, 55), (date, 16)));
                index++;
            }

            lines.Add("");
            lines.Add($"{messages.GetArrayLength()} message(s) \u2014 use N with read, reply, forward, move, flag, mark-read, send");
            return string.Join('\n', lines);
        }

        public static string MailDetail(JsonElement message)
        {
            if (message.ValueKind == JsonValueKind.Null || message.ValueKind == JsonValueKind.Undefined)
                return "Message not found.";

            var lines = new List<string> { "", new string('─', 60) };
            lines.Add($"From:    {GetFromName(message)} <{GetFromEmail(message)}>");

            if (message.TryGetProperty("toRecipients", out var to) && to.GetArrayLength() > 0)
            {
                var addrs = to.EnumerateArray()
                    .Select(r => r.TryGetProperty("emailAddress", out var ea) ? GetStr(ea, "address") : "")
                    .Where(a => !string.IsNullOrEmpty(a));
                lines.Add($"To:      {string.Join(", ", addrs)}");
            }

            if (message.TryGetProperty("ccRecipients", out var cc) && cc.GetArrayLength() > 0)
            {
                var addrs = cc.EnumerateArray()
                    .Select(r => r.TryGetProperty("emailAddress", out var ea) ? GetStr(ea, "address") : "")
                    .Where(a => !string.IsNullOrEmpty(a));
                lines.Add($"Cc:      {string.Join(", ", addrs)}");
            }

            lines.Add($"Subject: {GetStr(message, "subject", "(no subject)")}");
            lines.Add($"Date:    {FormatDateTime(GetStr(message, "receivedDateTime"))}");
            lines.Add($"Read:    {(GetBool(message, "isRead") ? "yes" : "no")}");

            var importance = GetStr(message, "importance");
            if (!string.IsNullOrEmpty(importance) && importance != "normal")
                lines.Add($"Priority: {importance}");

            if (GetBool(message, "hasAttachments"))
                lines.Add("Attachments: yes");

            // Show attachment details if fetched via --attachments flag
            if (message.TryGetProperty("attachmentList", out var attList) &&
                attList.ValueKind == JsonValueKind.Array)
            {
                foreach (var att in attList.EnumerateArray())
                {
                    var attName = att.TryGetProperty("name", out var an) ? an.GetString() ?? "unnamed" : "unnamed";
                    var attSize = att.TryGetProperty("size", out var asize) ? asize.GetInt64() : 0;
                    var inline = att.TryGetProperty("isInline", out var ai) && ai.GetBoolean() ? " [inline]" : "";
                    lines.Add($"  📎 {attName} ({FormatSizeHelper(attSize)}){inline}");
                }
            }

            lines.Add($"ID:      {GetStr(message, "id")}");
            lines.Add(new string('─', 60));
            lines.Add("");

            var body = "";
            if (message.TryGetProperty("body", out var bodyObj))
                body = GetStr(bodyObj, "content");
            if (string.IsNullOrEmpty(body))
                body = GetStr(message, "bodyPreview", "(empty body)");

            // Convert HTML body to readable text for CLI display
            var contentType = message.TryGetProperty("body", out var bt) ? GetStr(bt, "contentType") : "";
            if (contentType.Equals("HTML", StringComparison.OrdinalIgnoreCase) || HtmlToText.IsHtml(body))
                body = HtmlToText.Convert(body);

            lines.Add(body);
            lines.Add("");

            return string.Join('\n', lines);
        }

        public static string FolderList(JsonElement folders)
        {
            if (folders.ValueKind != JsonValueKind.Array || folders.GetArrayLength() == 0)
                return "No folders found.";

            var lines = new List<string> { "" };
            lines.Add(PadColumns(
                ("Folder", 30), ("Unread", 8), ("Total", 8), ("ID", 40)));
            lines.Add(new string('─', 88));

            foreach (var folder in folders.EnumerateArray())
            {
                lines.Add(PadColumns(
                    (Truncate(GetStr(folder, "displayName"), 28), 30),
                    (GetInt(folder, "unreadItemCount").ToString(), 8),
                    (GetInt(folder, "totalItemCount").ToString(), 8),
                    (Truncate(GetStr(folder, "id"), 38), 40)));
            }
            lines.Add("");
            return string.Join('\n', lines);
        }

        public static string EventList(JsonElement events, string title = "Events")
        {
            if (events.ValueKind != JsonValueKind.Array || events.GetArrayLength() == 0)
                return $"\nNo events for \"{title}\".";

            var lines = new List<string> { $"\n📅 {title}", new string('─', 80) };

            foreach (var evt in events.EnumerateArray())
            {
                var startTime = FormatTime(evt.TryGetProperty("start", out var s) ? GetStr(s, "dateTime") : null);
                var endTime = FormatTime(evt.TryGetProperty("end", out var e) ? GetStr(e, "dateTime") : null);
                var isAllDay = GetBool(evt, "isAllDay");
                var timeRange = isAllDay ? "All day    " : $"{startTime}-{endTime}";
                var location = evt.TryGetProperty("location", out var loc) ? GetStr(loc, "displayName") : "";
                var locationStr = !string.IsNullOrEmpty(location) ? $" @ {location}" : "";
                var cancelled = GetBool(evt, "isCancelled") ? " [CANCELLED]" : "";

                lines.Add($"  {timeRange}  {GetStr(evt, "subject", "(no subject)")}{locationStr}{cancelled}");
            }

            lines.Add(new string('─', 80));
            lines.Add($"{events.GetArrayLength()} event(s)\n");
            return string.Join('\n', lines);
        }

        public static string EventDetail(JsonElement evt)
        {
            if (evt.ValueKind == JsonValueKind.Null || evt.ValueKind == JsonValueKind.Undefined)
                return "Event not found.";

            var lines = new List<string> { "", new string('─', 60) };
            lines.Add($"Subject:   {GetStr(evt, "subject", "(no subject)")}");
            lines.Add($"Start:     {FormatDateTime(evt.TryGetProperty("start", out var s) ? GetStr(s, "dateTime") : null)}");
            lines.Add($"End:       {FormatDateTime(evt.TryGetProperty("end", out var e) ? GetStr(e, "dateTime") : null)}");

            if (evt.TryGetProperty("location", out var loc) && !string.IsNullOrEmpty(GetStr(loc, "displayName")))
                lines.Add($"Location:  {GetStr(loc, "displayName")}");

            if (evt.TryGetProperty("organizer", out var org) && org.TryGetProperty("emailAddress", out var orgAddr))
                lines.Add($"Organizer: {GetStr(orgAddr, "name")} <{GetStr(orgAddr, "address")}>");

            if (evt.TryGetProperty("attendees", out var attendees) && attendees.GetArrayLength() > 0)
            {
                lines.Add("Attendees:");
                foreach (var a in attendees.EnumerateArray())
                {
                    var email = a.TryGetProperty("emailAddress", out var ea) ? GetStr(ea, "address") : "";
                    var type = GetStr(a, "type");
                    var status = a.TryGetProperty("status", out var st) ? GetStr(st, "response", "none") : "none";
                    lines.Add($"  {email} ({type}, {status})");
                }
            }

            lines.Add($"Status:    {GetStr(evt, "showAs", "unknown")}");
            lines.Add($"All Day:   {(GetBool(evt, "isAllDay") ? "yes" : "no")}");
            lines.Add($"ID:        {GetStr(evt, "id")}");
            lines.Add(new string('─', 60));

            if (evt.TryGetProperty("body", out var body))
            {
                var content = GetStr(body, "content");
                if (!string.IsNullOrEmpty(content))
                {
                    // Convert HTML body to readable text for CLI display
                    var ct = GetStr(body, "contentType");
                    if (ct.Equals("HTML", StringComparison.OrdinalIgnoreCase) || HtmlToText.IsHtml(content))
                        content = HtmlToText.Convert(content);
                    lines.Add("");
                    lines.Add(content);
                }
            }
            lines.Add("");
            return string.Join('\n', lines);
        }

        public static string CalendarList(JsonElement calendars)
        {
            if (calendars.ValueKind != JsonValueKind.Array || calendars.GetArrayLength() == 0)
                return "No calendars found.";

            var lines = new List<string> { "" };
            lines.Add(PadColumns(("Calendar", 35), ("Color", 15), ("Owner", 30)));
            lines.Add(new string('─', 82));

            foreach (var cal in calendars.EnumerateArray())
            {
                var owner = cal.TryGetProperty("owner", out var o) ? GetStr(o, "address") : "";
                lines.Add(PadColumns(
                    (Truncate(GetStr(cal, "name"), 33), 35),
                    (GetStr(cal, "color"), 15),
                    (Truncate(owner, 28), 30)));
            }
            lines.Add("");
            return string.Join('\n', lines);
        }

        public static string ContactList(JsonElement contacts)
        {
            if (contacts.ValueKind != JsonValueKind.Array || contacts.GetArrayLength() == 0)
                return "No contacts found.";

            var lines = new List<string> { "" };
            lines.Add(PadColumns(("Name", 30), ("Email", 35), ("Company", 20), ("Source", 10)));
            lines.Add(new string('─', 97));

            foreach (var contact in contacts.EnumerateArray())
            {
                var email = "";
                if (contact.TryGetProperty("emailAddresses", out var emails) &&
                    emails.ValueKind == JsonValueKind.Array)
                {
                    var first = emails.EnumerateArray().FirstOrDefault();
                    if (first.ValueKind == JsonValueKind.Object)
                        email = GetStr(first, "address");
                }

                lines.Add(PadColumns(
                    (Truncate(GetStr(contact, "displayName"), 28), 30),
                    (Truncate(email, 33), 35),
                    (Truncate(GetStr(contact, "companyName"), 18), 20),
                    (GetStr(contact, "source"), 10)));
            }
            lines.Add($"\n{contacts.GetArrayLength()} contact(s)\n");
            return string.Join('\n', lines);
        }

        public static string AttachmentList(JsonElement data)
        {
            if (data.ValueKind != JsonValueKind.Array || data.GetArrayLength() == 0)
                return "No attachments found.";

            var lines = new List<string> { "", "Attachments:" };
            lines.Add(new string('─', 80));
            lines.Add(PadColumns(
                ("Name", 35), ("Size", 12), ("Type", 25), ("Inline", 6)));
            lines.Add(new string('─', 80));

            foreach (var att in data.EnumerateArray())
            {
                var name = att.TryGetProperty("name", out var n) ? n.GetString() ?? "unnamed" : "unnamed";
                var size = att.TryGetProperty("size", out var s) ? s.GetInt64() : 0;
                var contentType = att.TryGetProperty("contentType", out var ct) ? ct.GetString() ?? "" : "";
                var isInline = att.TryGetProperty("isInline", out var il) && il.GetBoolean();

                lines.Add(PadColumns(
                    (Truncate(name, 33), 35),
                    (FormatSizeHelper(size), 12),
                    (Truncate(contentType, 23), 25),
                    (isInline ? "yes" : "no", 6)));
            }
            lines.Add($"\n{data.GetArrayLength()} attachment(s)\n");
            return string.Join('\n', lines);
        }

        private static string FormatSizeHelper(long bytes)
        {
            if (bytes < 1024) return $"{bytes} B";
            if (bytes < 1024 * 1024) return $"{bytes / 1024.0:F1} KB";
            if (bytes < 1024L * 1024 * 1024) return $"{bytes / (1024.0 * 1024):F1} MB";
            return $"{bytes / (1024.0 * 1024 * 1024):F1} GB";
        }

        public static string Generic(JsonElement data)
        {
            if (data.ValueKind == JsonValueKind.Null || data.ValueKind == JsonValueKind.Undefined)
                return "";
            if (data.ValueKind == JsonValueKind.String)
                return data.GetString() ?? "";
            return JsonSerializer.Serialize(data, OutlookCliJsonContext.Default.JsonElement);
        }
    }

    // ══════════════════════════════════════════════════════
    //  JSON FORMAT
    // ══════════════════════════════════════════════════════

    public static class JsonFormatter
    {
        public static string Format(JsonElement data) =>
            JsonSerializer.Serialize(data, OutlookCliJsonContext.Default.JsonElement);
    }

    // ══════════════════════════════════════════════════════
    //  MARKDOWN FORMAT
    // ══════════════════════════════════════════════════════

    public static class MarkdownFormatter
    {
        /// <summary>Escape markdown table-breaking characters: pipe and newline.</summary>
        private static string EscMd(string? str)
        {
            if (string.IsNullOrEmpty(str)) return "";
            return str.Replace("|", "\\|").Replace("\n", " ");
        }

        private static string FmtDate(string? iso)
        {
            if (string.IsNullOrEmpty(iso)) return "";
            try { return DateTime.Parse(iso).ToString("yyyy-MM-dd HH:mm"); }
            catch { return iso; }
        }

        private static string FmtTime(string? iso) => FormatTime(iso);

        public static string MailList(JsonElement messages)
        {
            if (messages.ValueKind != JsonValueKind.Array || messages.GetArrayLength() == 0)
                return "No messages found.";

            var lines = new List<string>
            {
                "| | From | Subject | Date |",
                "|---|---|---|---|"
            };

            foreach (var msg in messages.EnumerateArray())
            {
                var marker = GetBool(msg, "isRead") ? "" : "●";
                var flagStatus = msg.TryGetProperty("flag", out var flag) ? GetStr(flag, "flagStatus") : "";
                var flagStr = flagStatus == "flagged" ? " ⚑" : "";
                var from = EscMd(GetFromAddress(msg));
                var subject = EscMd(GetStr(msg, "subject", "(no subject)"));
                var date = FmtDate(GetStr(msg, "receivedDateTime"));
                lines.Add($"| {marker}{flagStr} | {from} | {subject} | {date} |");
            }

            lines.Add("");
            lines.Add($"*{messages.GetArrayLength()} message(s)*");
            return string.Join('\n', lines);
        }

        public static string MailDetail(JsonElement message)
        {
            if (message.ValueKind == JsonValueKind.Null) return "Message not found.";

            var lines = new List<string>();
            lines.Add($"## {EscMd(GetStr(message, "subject", "(no subject)"))}");
            lines.Add("");
            lines.Add("| Field | Value |");
            lines.Add("|---|---|");
            lines.Add($"| **From** | {EscMd(GetFromName(message))} <{GetFromEmail(message)}> |");

            if (message.TryGetProperty("toRecipients", out var to) && to.GetArrayLength() > 0)
            {
                var addrs = to.EnumerateArray()
                    .Select(r => r.TryGetProperty("emailAddress", out var ea) ? EscMd(GetStr(ea, "address")) : "")
                    .Where(a => !string.IsNullOrEmpty(a));
                lines.Add($"| **To** | {string.Join(", ", addrs)} |");
            }

            if (message.TryGetProperty("ccRecipients", out var cc) && cc.GetArrayLength() > 0)
            {
                var addrs = cc.EnumerateArray()
                    .Select(r => r.TryGetProperty("emailAddress", out var ea) ? EscMd(GetStr(ea, "address")) : "")
                    .Where(a => !string.IsNullOrEmpty(a));
                lines.Add($"| **Cc** | {string.Join(", ", addrs)} |");
            }

            lines.Add($"| **Date** | {FmtDate(GetStr(message, "receivedDateTime"))} |");
            lines.Add($"| **Read** | {(GetBool(message, "isRead") ? "Yes" : "No")} |");

            var importance = GetStr(message, "importance");
            if (!string.IsNullOrEmpty(importance) && importance != "normal")
                lines.Add($"| **Priority** | {importance} |");
            if (GetBool(message, "hasAttachments"))
                lines.Add("| **Attachments** | Yes |");
            lines.Add($"| **ID** | `{GetStr(message, "id")}` |");

            lines.Add("");
            lines.Add("---");
            lines.Add("");

            var body = message.TryGetProperty("body", out var b) ? GetStr(b, "content") : "";
            if (string.IsNullOrEmpty(body))
                body = GetStr(message, "bodyPreview", "*(empty body)*");
            lines.Add(body);

            return string.Join('\n', lines);
        }

        public static string FolderList(JsonElement folders)
        {
            if (folders.ValueKind != JsonValueKind.Array || folders.GetArrayLength() == 0)
                return "No folders found.";

            var lines = new List<string>
            {
                "| Folder | Unread | Total | ID |",
                "|---|---|---|---|"
            };

            foreach (var f in folders.EnumerateArray())
            {
                lines.Add($"| {EscMd(GetStr(f, "displayName"))} | {GetInt(f, "unreadItemCount")} | {GetInt(f, "totalItemCount")} | `{GetStr(f, "id")}` |");
            }
            return string.Join('\n', lines);
        }

        public static string EventList(JsonElement events, string title = "Events")
        {
            if (events.ValueKind != JsonValueKind.Array || events.GetArrayLength() == 0)
                return $"No events for \"{title}\".";

            var lines = new List<string> { $"## 📅 {title}", "" };
            lines.Add("| Time | Subject | Location |");
            lines.Add("|---|---|---|");

            foreach (var evt in events.EnumerateArray())
            {
                var start = FmtTime(evt.TryGetProperty("start", out var s) ? GetStr(s, "dateTime") : null);
                var end = FmtTime(evt.TryGetProperty("end", out var e) ? GetStr(e, "dateTime") : null);
                var isAllDay = GetBool(evt, "isAllDay");
                var time = isAllDay ? "All day" : $"{start}–{end}";
                var subject = EscMd(GetStr(evt, "subject", "(no subject)"));
                var location = EscMd(evt.TryGetProperty("location", out var loc) ? GetStr(loc, "displayName") : "");
                var cancelled = GetBool(evt, "isCancelled") ? " ~~CANCELLED~~" : "";
                lines.Add($"| {time} | {subject}{cancelled} | {location} |");
            }

            lines.Add("");
            lines.Add($"*{events.GetArrayLength()} event(s)*");
            return string.Join('\n', lines);
        }

        public static string EventDetail(JsonElement evt)
        {
            if (evt.ValueKind == JsonValueKind.Null) return "Event not found.";

            var lines = new List<string> { $"## {EscMd(GetStr(evt, "subject", "(no subject)"))}", "" };
            lines.Add("| Field | Value |");
            lines.Add("|---|---|");
            lines.Add($"| **Start** | {FmtDate(evt.TryGetProperty("start", out var s) ? GetStr(s, "dateTime") : null)} |");
            lines.Add($"| **End** | {FmtDate(evt.TryGetProperty("end", out var e) ? GetStr(e, "dateTime") : null)} |");

            if (evt.TryGetProperty("location", out var loc) && !string.IsNullOrEmpty(GetStr(loc, "displayName")))
                lines.Add($"| **Location** | {EscMd(GetStr(loc, "displayName"))} |");
            if (evt.TryGetProperty("organizer", out var org) && org.TryGetProperty("emailAddress", out var orgAddr))
                lines.Add($"| **Organizer** | {EscMd(GetStr(orgAddr, "name"))} <{GetStr(orgAddr, "address")}> |");
            lines.Add($"| **Status** | {GetStr(evt, "showAs", "unknown")} |");
            lines.Add($"| **All Day** | {(GetBool(evt, "isAllDay") ? "Yes" : "No")} |");
            lines.Add($"| **ID** | `{GetStr(evt, "id")}` |");

            if (evt.TryGetProperty("attendees", out var attendees) && attendees.GetArrayLength() > 0)
            {
                lines.Add("");
                lines.Add("### Attendees");
                lines.Add("");
                lines.Add("| Email | Type | Response |");
                lines.Add("|---|---|---|");
                foreach (var a in attendees.EnumerateArray())
                {
                    var email = a.TryGetProperty("emailAddress", out var ea) ? EscMd(GetStr(ea, "address")) : "";
                    var type = GetStr(a, "type");
                    var status = a.TryGetProperty("status", out var st) ? GetStr(st, "response", "none") : "none";
                    lines.Add($"| {email} | {type} | {status} |");
                }
            }

            if (evt.TryGetProperty("body", out var body) && !string.IsNullOrEmpty(GetStr(body, "content")))
            {
                lines.Add("");
                lines.Add("---");
                lines.Add("");
                lines.Add(GetStr(body, "content"));
            }

            return string.Join('\n', lines);
        }

        public static string CalendarList(JsonElement calendars)
        {
            if (calendars.ValueKind != JsonValueKind.Array || calendars.GetArrayLength() == 0)
                return "No calendars found.";

            var lines = new List<string>
            {
                "| Calendar | Color | Owner |",
                "|---|---|---|"
            };

            foreach (var cal in calendars.EnumerateArray())
            {
                var owner = cal.TryGetProperty("owner", out var o) ? EscMd(GetStr(o, "address")) : "";
                lines.Add($"| {EscMd(GetStr(cal, "name"))} | {GetStr(cal, "color")} | {owner} |");
            }
            return string.Join('\n', lines);
        }

        public static string ContactList(JsonElement contacts)
        {
            if (contacts.ValueKind != JsonValueKind.Array || contacts.GetArrayLength() == 0)
                return "No contacts found.";

            var lines = new List<string>
            {
                "| Name | Email | Company | Source |",
                "|---|---|---|---|"
            };

            foreach (var c in contacts.EnumerateArray())
            {
                var email = "";
                if (c.TryGetProperty("emailAddresses", out var emails) &&
                    emails.ValueKind == JsonValueKind.Array)
                {
                    var first = emails.EnumerateArray().FirstOrDefault();
                    if (first.ValueKind == JsonValueKind.Object)
                        email = EscMd(GetStr(first, "address"));
                }

                lines.Add($"| {EscMd(GetStr(c, "displayName"))} | {email} | {EscMd(GetStr(c, "companyName"))} | {GetStr(c, "source")} |");
            }

            lines.Add("");
            lines.Add($"*{contacts.GetArrayLength()} contact(s)*");
            return string.Join('\n', lines);
        }

        public static string Generic(JsonElement data)
        {
            if (data.ValueKind == JsonValueKind.Null || data.ValueKind == JsonValueKind.Undefined) return "";
            if (data.ValueKind == JsonValueKind.String) return data.GetString() ?? "";
            return "```json\n" + JsonSerializer.Serialize(data, OutlookCliJsonContext.Default.JsonElement) + "\n```";
        }
    }

    // ══════════════════════════════════════════════════════
    //  HTML FORMAT
    // ══════════════════════════════════════════════════════

    public static class HtmlFormatter
    {
        /// <summary>Escape HTML-significant characters to prevent injection.</summary>
        private static string Esc(string? str) =>
            string.IsNullOrEmpty(str) ? "" : WebUtility.HtmlEncode(str);

        private static string FmtDate(string? iso)
        {
            if (string.IsNullOrEmpty(iso)) return "";
            try { return DateTime.Parse(iso).ToString("yyyy-MM-dd HH:mm"); }
            catch { return Esc(iso); }
        }

        private static string FmtTime(string? iso) => FormatTime(iso);

        private static string Table(string[] headers, List<string[]> rows)
        {
            var sb = new StringBuilder();
            sb.AppendLine("<table>");
            sb.AppendLine("<thead><tr>");
            foreach (var h in headers) sb.AppendLine($"  <th>{Esc(h)}</th>");
            sb.AppendLine("</tr></thead>");
            sb.AppendLine("<tbody>");
            foreach (var row in rows)
            {
                sb.AppendLine("<tr>");
                foreach (var cell in row) sb.AppendLine($"  <td>{cell}</td>");
                sb.AppendLine("</tr>");
            }
            sb.AppendLine("</tbody>");
            sb.AppendLine("</table>");
            return sb.ToString();
        }

        private static string Dl(List<(string Term, string Def)> pairs)
        {
            var sb = new StringBuilder();
            sb.AppendLine("<dl>");
            foreach (var (term, def) in pairs)
                sb.AppendLine($"  <dt>{Esc(term)}</dt><dd>{def}</dd>");
            sb.AppendLine("</dl>");
            return sb.ToString();
        }

        public static string MailList(JsonElement messages)
        {
            if (messages.ValueKind != JsonValueKind.Array || messages.GetArrayLength() == 0)
                return "<p>No messages found.</p>";

            var rows = new List<string[]>();
            foreach (var msg in messages.EnumerateArray())
            {
                var marker = GetBool(msg, "isRead") ? "" : "<strong>●</strong>";
                var flagStatus = msg.TryGetProperty("flag", out var flag) ? GetStr(flag, "flagStatus") : "";
                var flagStr = flagStatus == "flagged" ? " ⚑" : "";
                var from = Esc(GetFromAddress(msg));
                var subject = Esc(GetStr(msg, "subject", "(no subject)"));
                var date = FmtDate(GetStr(msg, "receivedDateTime"));
                rows.Add(new[] { $"{marker}{flagStr}", from, subject, date });
            }

            return Table(new[] { "", "From", "Subject", "Date" }, rows) +
                   $"\n<p>{messages.GetArrayLength()} message(s)</p>";
        }

        public static string MailDetail(JsonElement message)
        {
            if (message.ValueKind == JsonValueKind.Null) return "<p>Message not found.</p>";

            var pairs = new List<(string, string)>();
            pairs.Add(("From", $"{Esc(GetFromName(message))} &lt;{Esc(GetFromEmail(message))}&gt;"));

            if (message.TryGetProperty("toRecipients", out var to) && to.GetArrayLength() > 0)
            {
                var addrs = to.EnumerateArray()
                    .Select(r => r.TryGetProperty("emailAddress", out var ea) ? Esc(GetStr(ea, "address")) : "")
                    .Where(a => !string.IsNullOrEmpty(a));
                pairs.Add(("To", string.Join(", ", addrs)));
            }
            if (message.TryGetProperty("ccRecipients", out var cc) && cc.GetArrayLength() > 0)
            {
                var addrs = cc.EnumerateArray()
                    .Select(r => r.TryGetProperty("emailAddress", out var ea) ? Esc(GetStr(ea, "address")) : "")
                    .Where(a => !string.IsNullOrEmpty(a));
                pairs.Add(("Cc", string.Join(", ", addrs)));
            }

            pairs.Add(("Subject", Esc(GetStr(message, "subject", "(no subject)"))));
            pairs.Add(("Date", FmtDate(GetStr(message, "receivedDateTime"))));
            pairs.Add(("Read", GetBool(message, "isRead") ? "Yes" : "No"));

            var importance = GetStr(message, "importance");
            if (!string.IsNullOrEmpty(importance) && importance != "normal")
                pairs.Add(("Priority", Esc(importance)));
            if (GetBool(message, "hasAttachments"))
                pairs.Add(("Attachments", "Yes"));
            pairs.Add(("ID", $"<code>{Esc(GetStr(message, "id"))}</code>"));

            var body = message.TryGetProperty("body", out var b) ? GetStr(b, "content") : "";
            if (string.IsNullOrEmpty(body))
                body = Esc(GetStr(message, "bodyPreview", "")) ?? "<em>(empty body)</em>";

            return $"<h2>{Esc(GetStr(message, "subject", "(no subject)"))}</h2>\n{Dl(pairs)}\n<hr>\n<div class=\"body\">{body}</div>";
        }

        public static string FolderList(JsonElement folders)
        {
            if (folders.ValueKind != JsonValueKind.Array || folders.GetArrayLength() == 0)
                return "<p>No folders found.</p>";

            var rows = new List<string[]>();
            foreach (var f in folders.EnumerateArray())
            {
                rows.Add(new[]
                {
                    Esc(GetStr(f, "displayName")),
                    GetInt(f, "unreadItemCount").ToString(),
                    GetInt(f, "totalItemCount").ToString(),
                    $"<code>{Esc(GetStr(f, "id"))}</code>"
                });
            }
            return Table(new[] { "Folder", "Unread", "Total", "ID" }, rows);
        }

        public static string EventList(JsonElement events, string title = "Events")
        {
            if (events.ValueKind != JsonValueKind.Array || events.GetArrayLength() == 0)
                return $"<p>No events for \"{Esc(title)}\".</p>";

            var rows = new List<string[]>();
            foreach (var evt in events.EnumerateArray())
            {
                var start = FmtTime(evt.TryGetProperty("start", out var s) ? GetStr(s, "dateTime") : null);
                var end = FmtTime(evt.TryGetProperty("end", out var e) ? GetStr(e, "dateTime") : null);
                var isAllDay = GetBool(evt, "isAllDay");
                var time = isAllDay ? "All day" : $"{start}–{end}";
                var subject = Esc(GetStr(evt, "subject", "(no subject)"));
                if (GetBool(evt, "isCancelled")) subject = $"<s>{subject}</s> [CANCELLED]";
                var location = Esc(evt.TryGetProperty("location", out var loc) ? GetStr(loc, "displayName") : "");
                rows.Add(new[] { time, subject, location });
            }

            return $"<h2>📅 {Esc(title)}</h2>\n{Table(new[] { "Time", "Subject", "Location" }, rows)}\n<p>{events.GetArrayLength()} event(s)</p>";
        }

        public static string EventDetail(JsonElement evt)
        {
            if (evt.ValueKind == JsonValueKind.Null) return "<p>Event not found.</p>";

            var pairs = new List<(string, string)>
            {
                ("Subject", Esc(GetStr(evt, "subject", "(no subject)"))),
                ("Start", FmtDate(evt.TryGetProperty("start", out var s) ? GetStr(s, "dateTime") : null)),
                ("End", FmtDate(evt.TryGetProperty("end", out var e) ? GetStr(e, "dateTime") : null))
            };

            if (evt.TryGetProperty("location", out var loc) && !string.IsNullOrEmpty(GetStr(loc, "displayName")))
                pairs.Add(("Location", Esc(GetStr(loc, "displayName"))));
            if (evt.TryGetProperty("organizer", out var org) && org.TryGetProperty("emailAddress", out var orgAddr))
                pairs.Add(("Organizer", $"{Esc(GetStr(orgAddr, "name"))} &lt;{Esc(GetStr(orgAddr, "address"))}&gt;"));
            pairs.Add(("Status", Esc(GetStr(evt, "showAs", "unknown"))));
            pairs.Add(("All Day", GetBool(evt, "isAllDay") ? "Yes" : "No"));
            pairs.Add(("ID", $"<code>{Esc(GetStr(evt, "id"))}</code>"));

            var attendeeHtml = "";
            if (evt.TryGetProperty("attendees", out var attendees) && attendees.GetArrayLength() > 0)
            {
                var rows = new List<string[]>();
                foreach (var a in attendees.EnumerateArray())
                {
                    var email = a.TryGetProperty("emailAddress", out var ea) ? Esc(GetStr(ea, "address")) : "";
                    rows.Add(new[] { email, Esc(GetStr(a, "type")), Esc(a.TryGetProperty("status", out var st) ? GetStr(st, "response", "none") : "none") });
                }
                attendeeHtml = $"\n<h3>Attendees</h3>\n{Table(new[] { "Email", "Type", "Response" }, rows)}";
            }

            var body = evt.TryGetProperty("body", out var bodyEl) ? GetStr(bodyEl, "content") : "";
            var bodyHtml = !string.IsNullOrEmpty(body) ? $"\n<hr>\n<div class=\"body\">{body}</div>" : "";

            return $"<h2>{Esc(GetStr(evt, "subject", "(no subject)"))}</h2>\n{Dl(pairs)}{attendeeHtml}{bodyHtml}";
        }

        public static string CalendarList(JsonElement calendars)
        {
            if (calendars.ValueKind != JsonValueKind.Array || calendars.GetArrayLength() == 0)
                return "<p>No calendars found.</p>";

            var rows = new List<string[]>();
            foreach (var cal in calendars.EnumerateArray())
            {
                var owner = cal.TryGetProperty("owner", out var o) ? Esc(GetStr(o, "address")) : "";
                rows.Add(new[] { Esc(GetStr(cal, "name")), Esc(GetStr(cal, "color")), owner });
            }
            return Table(new[] { "Calendar", "Color", "Owner" }, rows);
        }

        public static string ContactList(JsonElement contacts)
        {
            if (contacts.ValueKind != JsonValueKind.Array || contacts.GetArrayLength() == 0)
                return "<p>No contacts found.</p>";

            var rows = new List<string[]>();
            foreach (var c in contacts.EnumerateArray())
            {
                var email = "";
                if (c.TryGetProperty("emailAddresses", out var emails) && emails.ValueKind == JsonValueKind.Array)
                {
                    var first = emails.EnumerateArray().FirstOrDefault();
                    if (first.ValueKind == JsonValueKind.Object)
                        email = Esc(GetStr(first, "address"));
                }
                rows.Add(new[] { Esc(GetStr(c, "displayName")), email, Esc(GetStr(c, "companyName")), Esc(GetStr(c, "source")) });
            }
            return Table(new[] { "Name", "Email", "Company", "Source" }, rows) +
                   $"\n<p>{contacts.GetArrayLength()} contact(s)</p>";
        }

        public static string Generic(JsonElement data)
        {
            if (data.ValueKind == JsonValueKind.Null || data.ValueKind == JsonValueKind.Undefined) return "";
            if (data.ValueKind == JsonValueKind.String) return $"<pre>{Esc(data.GetString())}</pre>";
            return $"<pre><code>{Esc(JsonSerializer.Serialize(data, OutlookCliJsonContext.Default.JsonElement))}</code></pre>";
        }
    }

    // ══════════════════════════════════════════════════════
    //  RENDER DISPATCHER
    // ══════════════════════════════════════════════════════

    /// <summary>
    /// Render data into a string for the given entity type and format.
    ///
    /// Dispatch logic:
    ///   1. "json" format → bypass renderers, use JSON.stringify directly
    ///   2. Look up the renderer by format name (text, markdown, html)
    ///   3. Look up the entity-specific function on the renderer
    ///   4. Fall back to generic if entity type function doesn't exist
    /// </summary>
    /// <param name="data">The data to render.</param>
    /// <param name="entityType">One of: mailList, mailDetail, folderList,
    /// eventList, eventDetail, calendarList, contactList, generic.</param>
    /// <param name="format">One of: text, json, markdown, md, html.</param>
    /// <param name="extra">Extra arg for renderer (e.g., title for eventList).</param>
    public static string FormatOutput(JsonElement data, string entityType, string format = "text", string? extra = null)
    {
        if (format == "json")
            return JsonFormatter.Format(data);

        // Normalize "md" alias
        if (format == "md") format = "markdown";

        return format switch
        {
            "markdown" => entityType switch
            {
                "mailList" => MarkdownFormatter.MailList(data),
                "mailDetail" => MarkdownFormatter.MailDetail(data),
                "folderList" => MarkdownFormatter.FolderList(data),
                "eventList" => MarkdownFormatter.EventList(data, extra ?? "Events"),
                "eventDetail" => MarkdownFormatter.EventDetail(data),
                "calendarList" => MarkdownFormatter.CalendarList(data),
                "contactList" => MarkdownFormatter.ContactList(data),
                "attachmentList" => TextFormatter.AttachmentList(data),
                _ => MarkdownFormatter.Generic(data),
            },
            "html" => entityType switch
            {
                "mailList" => HtmlFormatter.MailList(data),
                "mailDetail" => HtmlFormatter.MailDetail(data),
                "folderList" => HtmlFormatter.FolderList(data),
                "eventList" => HtmlFormatter.EventList(data, extra ?? "Events"),
                "eventDetail" => HtmlFormatter.EventDetail(data),
                "calendarList" => HtmlFormatter.CalendarList(data),
                "contactList" => HtmlFormatter.ContactList(data),
                "attachmentList" => TextFormatter.AttachmentList(data),
                _ => HtmlFormatter.Generic(data),
            },
            _ => entityType switch // text (default)
            {
                "mailList" => TextFormatter.MailList(data),
                "mailDetail" => TextFormatter.MailDetail(data),
                "folderList" => TextFormatter.FolderList(data),
                "eventList" => TextFormatter.EventList(data, extra ?? "Events"),
                "eventDetail" => TextFormatter.EventDetail(data),
                "calendarList" => TextFormatter.CalendarList(data),
                "contactList" => TextFormatter.ContactList(data),
                "attachmentList" => TextFormatter.AttachmentList(data),
                _ => TextFormatter.Generic(data),
            },
        };
    }

    /// <summary>
    /// Resolve the output format from global options.
    ///
    /// Priority: --format flag &gt; --json shorthand &gt; default "text"
    /// </summary>
    public static string ResolveFormat(string? format, bool json)
    {
        if (!string.IsNullOrEmpty(format)) return format;
        if (json) return "json";
        return "text";
    }

    /// <summary>
    /// Write rendered content to a file or stdout.
    ///
    /// When outputFile is specified (--output flag), writes to disk instead of stdout.
    /// </summary>
    public static async Task WriteOutputAsync(string content, string? outputFile)
    {
        if (!string.IsNullOrEmpty(outputFile))
        {
            await File.WriteAllTextAsync(outputFile, content + "\n");
        }
        else
        {
            Console.Write(content + "\n");
        }
    }

    /// <summary>
    /// All-in-one: render data and write to the appropriate destination.
    /// </summary>
    public static async Task OutputAsync(
        JsonElement data, string entityType, string? format, bool json, string? outputFile, string? extra = null)
    {
        var resolvedFormat = ResolveFormat(format, json);
        var content = FormatOutput(data, entityType, resolvedFormat, extra);
        await WriteOutputAsync(content, outputFile);
    }
}
