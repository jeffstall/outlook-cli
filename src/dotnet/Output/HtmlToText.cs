using System.Text.RegularExpressions;

namespace Microsoft.M365Tool.Cli.Output;

/// <summary>
/// Converts HTML email bodies to readable plain text for CLI display.
///
/// Uses regex-based stripping for the common patterns in email HTML
/// (paragraphs, line breaks, links, lists, bold/italic). Not a full
/// HTML parser — handles 90%+ of real-world email HTML adequately.
///
/// Node.js equivalent: src/node/output/html-to-text.js
/// </summary>
public static partial class HtmlToText
{
    /// <summary>
    /// Convert HTML to readable plain text.
    /// If input doesn't contain HTML tags, returns it unchanged.
    /// </summary>
    public static string Convert(string? html)
    {
        if (string.IsNullOrEmpty(html)) return "";

        // If it doesn't look like HTML, return as-is
        if (!HtmlTagRegex().IsMatch(html)) return html;

        var text = html;

        // Remove style and script blocks entirely
        text = StyleRegex().Replace(text, "");
        text = ScriptRegex().Replace(text, "");

        // Remove HTML comments
        text = CommentRegex().Replace(text, "");

        // Convert common block elements to line breaks
        text = BrRegex().Replace(text, "\n");
        text = ClosePRegex().Replace(text, "\n\n");
        text = CloseDivRegex().Replace(text, "\n");
        text = CloseHeadingRegex().Replace(text, "\n\n");
        text = CloseTrRegex().Replace(text, "\n");
        text = CloseLiRegex().Replace(text, "\n");

        // Convert list items to bullet points
        text = OpenLiRegex().Replace(text, "  • ");

        // Convert links: <a href="url">text</a> → text (url)
        text = LinkRegex().Replace(text, m =>
        {
            var url = m.Groups[1].Value.Trim();
            var linkText = m.Groups[2].Value.Trim();
            if (linkText == url || string.IsNullOrEmpty(linkText)) return url;
            return $"{linkText} ({url})";
        });

        // Convert images to [alt] or [image]
        text = ImgAltRegex().Replace(text, "[$1]");
        text = ImgRegex().Replace(text, "[image]");

        // Convert <hr> to a separator line
        text = HrRegex().Replace(text, "\n" + new string('─', 40) + "\n");

        // Convert table cells: add spacing between td/th
        text = CloseTdThRegex().Replace(text, "\t");

        // Convert <strong>/<b> to *text*
        text = BoldRegex().Replace(text, "*$1*");

        // Convert <em>/<i> to _text_
        text = ItalicRegex().Replace(text, "_$1_");

        // Strip remaining HTML tags
        text = AnyTagRegex().Replace(text, "");

        // Decode common HTML entities
        text = text.Replace("&nbsp;", " ");
        text = text.Replace("&amp;", "&");
        text = text.Replace("&lt;", "<");
        text = text.Replace("&gt;", ">");
        text = text.Replace("&quot;", "\"");
        text = text.Replace("&#39;", "'");
        text = text.Replace("&apos;", "'");

        // Decode numeric entities
        text = NumericEntityRegex().Replace(text, m =>
            ((char)int.Parse(m.Groups[1].Value)).ToString());
        text = HexEntityRegex().Replace(text, m =>
            ((char)int.Parse(m.Groups[1].Value, System.Globalization.NumberStyles.HexNumber)).ToString());

        // Normalize whitespace
        text = HorizontalWhitespaceRegex().Replace(text, " ");
        text = LeadingWhitespaceRegex().Replace(text, "\n");
        text = TrailingWhitespaceRegex().Replace(text, "\n");
        text = ExcessiveNewlinesRegex().Replace(text, "\n\n");

        return text.Trim();
    }

    /// <summary>Check if content appears to be HTML.</summary>
    public static bool IsHtml(string? content) =>
        !string.IsNullOrEmpty(content) && HtmlTagRegex().IsMatch(content);

    // Source-generated regexes for NativeAOT compatibility
    [GeneratedRegex(@"<[a-z][\s\S]*>", RegexOptions.IgnoreCase)]
    private static partial Regex HtmlTagRegex();

    [GeneratedRegex(@"<style[\s\S]*?</style>", RegexOptions.IgnoreCase)]
    private static partial Regex StyleRegex();

    [GeneratedRegex(@"<script[\s\S]*?</script>", RegexOptions.IgnoreCase)]
    private static partial Regex ScriptRegex();

    [GeneratedRegex(@"<!--[\s\S]*?-->")]
    private static partial Regex CommentRegex();

    [GeneratedRegex(@"<br\s*/?>", RegexOptions.IgnoreCase)]
    private static partial Regex BrRegex();

    [GeneratedRegex(@"</p>", RegexOptions.IgnoreCase)]
    private static partial Regex ClosePRegex();

    [GeneratedRegex(@"</div>", RegexOptions.IgnoreCase)]
    private static partial Regex CloseDivRegex();

    [GeneratedRegex(@"</h[1-6]>", RegexOptions.IgnoreCase)]
    private static partial Regex CloseHeadingRegex();

    [GeneratedRegex(@"</tr>", RegexOptions.IgnoreCase)]
    private static partial Regex CloseTrRegex();

    [GeneratedRegex(@"</li>", RegexOptions.IgnoreCase)]
    private static partial Regex CloseLiRegex();

    [GeneratedRegex(@"<li[^>]*>", RegexOptions.IgnoreCase)]
    private static partial Regex OpenLiRegex();

    [GeneratedRegex(@"<a[^>]+href=""([^""]*?)""[^>]*>([^<]*?)</a>", RegexOptions.IgnoreCase)]
    private static partial Regex LinkRegex();

    [GeneratedRegex(@"<img[^>]+alt=""([^""]*?)""[^>]*>", RegexOptions.IgnoreCase)]
    private static partial Regex ImgAltRegex();

    [GeneratedRegex(@"<img[^>]*>", RegexOptions.IgnoreCase)]
    private static partial Regex ImgRegex();

    [GeneratedRegex(@"<hr[^>]*>", RegexOptions.IgnoreCase)]
    private static partial Regex HrRegex();

    [GeneratedRegex(@"</t[dh]>", RegexOptions.IgnoreCase)]
    private static partial Regex CloseTdThRegex();

    [GeneratedRegex(@"<(?:strong|b)>([\s\S]*?)</(?:strong|b)>", RegexOptions.IgnoreCase)]
    private static partial Regex BoldRegex();

    [GeneratedRegex(@"<(?:em|i)>([\s\S]*?)</(?:em|i)>", RegexOptions.IgnoreCase)]
    private static partial Regex ItalicRegex();

    [GeneratedRegex(@"<[^>]+>")]
    private static partial Regex AnyTagRegex();

    [GeneratedRegex(@"&#(\d+);")]
    private static partial Regex NumericEntityRegex();

    [GeneratedRegex(@"&#x([0-9a-fA-F]+);")]
    private static partial Regex HexEntityRegex();

    [GeneratedRegex(@"[ \t]+")]
    private static partial Regex HorizontalWhitespaceRegex();

    [GeneratedRegex(@"\n[ \t]+")]
    private static partial Regex LeadingWhitespaceRegex();

    [GeneratedRegex(@"[ \t]+\n")]
    private static partial Regex TrailingWhitespaceRegex();

    [GeneratedRegex(@"\n{3,}")]
    private static partial Regex ExcessiveNewlinesRegex();
}
