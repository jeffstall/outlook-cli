using System.Text.RegularExpressions;

namespace Microsoft.M365Tool.Cli.Output;

/// <summary>
/// Extracts the latest reply from an email thread body, stripping quoted content.
///
/// Email threads contain cascading quoted content — each reply includes the full
/// history of all previous replies. For LLM agents this wastes tokens because the
/// agent usually only needs the most recent response. This class detects common
/// reply patterns and strips everything below the first match.
///
/// Node.js equivalent: src/node/output/reply-extract.js
/// </summary>
public static partial class ReplyExtractor
{
    /// <summary>
    /// Extract the latest reply from plain text email content.
    ///
    /// Scans line-by-line for reply separator patterns and cuts at the first match.
    /// Patterns are ordered by specificity — the most unambiguous separators are
    /// checked first to minimize false positives.
    /// </summary>
    public static (string LatestReply, bool WasStripped) ExtractLatestReplyText(string? text)
    {
        if (string.IsNullOrEmpty(text))
            return (text ?? "", false);

        var lines = text.Split('\n');
        int cutIndex = -1;

        for (int i = 0; i < lines.Length; i++)
        {
            var trimmed = lines[i].Trim();

            // Pattern 1: Outlook horizontal separator (32+ underscores)
            // Outlook inserts a long underscore line between the new reply and the quoted
            // thread. This is the most reliable separator — it's never used in normal prose.
            if (OutlookSeparatorRegex().IsMatch(trimmed))
            {
                cutIndex = i;
                break;
            }

            // Pattern 2: "On <date> ... wrote:" reply header
            // Standard reply attribution line used by Gmail, Apple Mail, Thunderbird, etc.
            // Matches patterns like "On Mon, Jan 15, 2026 at 3:00 PM John Doe <john@x.com> wrote:"
            if (OnWroteRegex().IsMatch(trimmed))
            {
                cutIndex = i;
                break;
            }

            // Pattern 3: "-----Original Message-----" or similar separators
            // Classic Outlook reply/forward marker. The dashes vary in count but there
            // are always at least 3 on each side with "Original Message" in the middle.
            if (OriginalMessageRegex().IsMatch(trimmed))
            {
                cutIndex = i;
                break;
            }

            // Pattern 4: "From: <address>" forwarding block preceded by a blank line
            // Many email clients insert a "From: / Sent: / To: / Subject:" metadata block
            // before quoted content. We require a blank line before it and a Sent/Date/To/Subject
            // line after it to avoid false positives from signatures or body text that
            // happens to mention "From:".
            if (FromHeaderRegex().IsMatch(trimmed) && i > 0 && lines[i - 1].Trim().Length == 0)
            {
                // Lookahead: confirm next line looks like a reply metadata block
                if (i + 1 < lines.Length && ReplyMetadataRegex().IsMatch(lines[i + 1].Trim()))
                {
                    cutIndex = i;
                    break;
                }
            }

            // Pattern 5: 3+ consecutive lines starting with ">" (quoted content block)
            // Many plain-text email clients prefix quoted lines with ">". A single ">"
            // line could be a blockquote or aside, but 3+ consecutive lines reliably
            // indicate a quoted reply thread.
            if (trimmed.StartsWith('>'))
            {
                int consecutiveQuoted = 1;
                for (int j = i + 1; j < lines.Length && lines[j].Trim().StartsWith('>'); j++)
                {
                    consecutiveQuoted++;
                }
                if (consecutiveQuoted >= 3)
                {
                    cutIndex = i;
                    break;
                }
            }
        }

        if (cutIndex == -1)
            return (text, false);

        // Trim trailing whitespace from the extracted reply, matching Node.js behavior
        var reply = string.Join('\n', lines[..cutIndex]).TrimEnd();
        return (reply, true);
    }

    /// <summary>
    /// Extract the latest reply from HTML email content.
    ///
    /// Uses regex-based detection (consistent with the project's html-to-text approach)
    /// rather than a full DOM parser to avoid adding dependencies. Checks for known
    /// reply container elements and cuts at the first match.
    /// </summary>
    public static (string LatestReply, bool WasStripped) ExtractLatestReplyHtml(string? html)
    {
        if (string.IsNullOrEmpty(html))
            return (html ?? "", false);

        // Pattern 1: Outlook's <div id="appendonsend"> marker
        // Outlook inserts this invisible div at the boundary between new content and the
        // quoted thread. Everything after it is the previous conversation.
        var match = AppendOnSendRegex().Match(html);
        if (match.Success && match.Index > 0)
        {
            return (html[..match.Index].TrimEnd(), true);
        }

        // Pattern 2: Gmail's <div class="gmail_quote"> container
        // Gmail wraps the entire quoted thread in a div with this class. The new reply
        // content appears before it.
        match = GmailQuoteRegex().Match(html);
        if (match.Success && match.Index > 0)
        {
            return (html[..match.Index].TrimEnd(), true);
        }

        // Pattern 3: <blockquote type="cite"> — used by Apple Mail, Thunderbird, and others
        // Only match blockquotes with type="cite" to avoid stripping decorative blockquotes
        // that are part of the new reply content.
        match = BlockquoteCiteRegex().Match(html);
        if (match.Success && match.Index > 0)
        {
            return (html[..match.Index].TrimEnd(), true);
        }

        // Pattern 4: Outlook horizontal rule with display:inline-block styling
        // Outlook uses a specially-styled <hr> to separate the reply from quoted content.
        // The display:inline-block style distinguishes it from decorative <hr> tags.
        match = OutlookHrRegex().Match(html);
        if (match.Success && match.Index > 0)
        {
            return (html[..match.Index].TrimEnd(), true);
        }

        return (html, false);
    }

    /// <summary>
    /// Extract the latest reply from an email body, auto-detecting content type.
    /// </summary>
    /// <param name="content">The email body content.</param>
    /// <param name="contentType">"HTML" or "Text" (case-insensitive).</param>
    public static (string LatestReply, bool WasStripped) ExtractLatestReply(string? content, string? contentType)
    {
        if (string.Equals(contentType, "HTML", StringComparison.OrdinalIgnoreCase))
        {
            return ExtractLatestReplyHtml(content);
        }
        return ExtractLatestReplyText(content);
    }

    // --- Source-generated regexes for NativeAOT compatibility ---

    // 32+ underscores — Outlook's thread separator
    [GeneratedRegex(@"^_{32,}$")]
    private static partial Regex OutlookSeparatorRegex();

    // "On ... wrote:" reply attribution line (Gmail, Apple Mail, Thunderbird)
    [GeneratedRegex(@"^On\s.+wrote:\s*$", RegexOptions.IgnoreCase)]
    private static partial Regex OnWroteRegex();

    // "-----Original Message-----" classic Outlook separator
    [GeneratedRegex(@"^-{3,}\s*Original Message\s*-{3,}$", RegexOptions.IgnoreCase)]
    private static partial Regex OriginalMessageRegex();

    // "From: <address>" at start of line — potential forwarding block header
    [GeneratedRegex(@"^From:\s+\S+", RegexOptions.IgnoreCase)]
    private static partial Regex FromHeaderRegex();

    // Sent/Date/To/Subject metadata line — confirms a From: line is a reply block
    [GeneratedRegex(@"^(Sent|Date|To|Subject):\s", RegexOptions.IgnoreCase)]
    private static partial Regex ReplyMetadataRegex();

    // Outlook's appendonsend div — marks boundary between new content and quoted thread
    [GeneratedRegex(@"<div\s[^>]*id\s*=\s*[""']appendonsend[""'][^>]*>", RegexOptions.IgnoreCase)]
    private static partial Regex AppendOnSendRegex();

    // Gmail's gmail_quote div — wraps the entire quoted thread
    [GeneratedRegex(@"<div\s[^>]*class\s*=\s*[""']gmail_quote[""'][^>]*>", RegexOptions.IgnoreCase)]
    private static partial Regex GmailQuoteRegex();

    // <blockquote type="cite"> — standard reply quoting element (Apple Mail, Thunderbird)
    [GeneratedRegex(@"<blockquote[^>]*type\s*=\s*[""']cite[""'][^>]*>", RegexOptions.IgnoreCase)]
    private static partial Regex BlockquoteCiteRegex();

    // Outlook's styled <hr> separator — display:inline-block distinguishes it from decorative hrs
    [GeneratedRegex(@"<hr\s*[^>]*style\s*=\s*[""'][^""']*display\s*:\s*inline-block[^""']*[""'][^>]*>", RegexOptions.IgnoreCase)]
    private static partial Regex OutlookHrRegex();
}
