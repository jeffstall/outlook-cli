using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace Microsoft.M365Tool.Cli.Output;

/// <summary>
/// Markdown-to-HTML email template engine with {{variable}} substitution.
///
/// Converts markdown templates into email-safe HTML with inline styles. Designed for
/// composing rich-format emails from CLI templates — users write markdown with
/// {{placeholders}}, and the engine produces HTML that renders reliably across
/// Outlook, Gmail, Apple Mail, and other email clients.
///
/// Email HTML requires inline styles because most email clients strip &lt;style&gt;
/// blocks and ignore CSS classes. Every element gets its styles directly.
///
/// Node.js equivalent: src/node/output/template-engine.js (planned)
/// </summary>
public static partial class TemplateEngine
{
    // WHY: Email clients (especially Outlook) have notoriously inconsistent CSS support.
    // Using a simple, widely-supported font stack and inline styles ensures the output
    // looks reasonable everywhere without relying on CSS classes or <style> blocks.
    private const string FontFamily = "font-family: Calibri, Arial, Helvetica, sans-serif;";

    /// <summary>
    /// Substitutes {{variable}} placeholders in template text.
    ///
    /// Variable values are HTML-escaped to prevent XSS when the output is rendered
    /// as HTML. Unreferenced variables (those in the template but not in the dictionary)
    /// are left intact — this allows partial substitution and makes debugging easier
    /// when a variable name is misspelled.
    /// </summary>
    public static string SubstituteVariables(string template, Dictionary<string, string> variables)
    {
        if (string.IsNullOrEmpty(template) || variables == null || variables.Count == 0)
            return template ?? "";

        // WHY: We use a regex replacer callback instead of simple string.Replace so
        // we can HTML-encode each value at substitution time. This prevents XSS if
        // variable values contain <script> or other HTML — defense-in-depth since
        // the output is destined for an HTML email body.
        return VariablePlaceholderRegex().Replace(template, match =>
        {
            var varName = match.Groups[1].Value;
            if (variables.TryGetValue(varName, out var value))
            {
                // WHY: HTML-encode the value, not the placeholder. The template itself
                // may contain markdown that will be processed later, but user-supplied
                // values must be escaped to prevent injection.
                return WebUtility.HtmlEncode(value);
            }

            // WHY: Leave unmatched placeholders intact rather than stripping them.
            // This makes it obvious when a variable name is misspelled or missing,
            // and supports multi-pass substitution scenarios.
            return match.Value;
        });
    }

    /// <summary>
    /// Converts markdown to email-safe HTML with inline styles.
    ///
    /// Supports the markdown subset most useful for email composition: headings,
    /// bold, italic, links, lists, code blocks, inline code, and horizontal rules.
    /// Each HTML element gets inline styles because email clients strip CSS classes.
    /// </summary>
    public static string MarkdownToHtml(string markdown)
    {
        if (string.IsNullOrEmpty(markdown))
            return "";

        var lines = markdown.Replace("\r\n", "\n").Split('\n');
        var html = new StringBuilder();
        var inCodeBlock = false;
        var codeBlockContent = new StringBuilder();
        var inUnorderedList = false;
        var inOrderedList = false;

        for (int i = 0; i < lines.Length; i++)
        {
            var line = lines[i];

            // --- Fenced code blocks (```) ---
            // WHY: Code blocks must be detected first because their content should
            // NOT be processed for markdown formatting — backtick-fenced regions
            // are rendered verbatim with monospace styling.
            if (FencedCodeBlockRegex().IsMatch(line))
            {
                if (inCodeBlock)
                {
                    // Closing fence — emit accumulated code block
                    html.Append("<pre style=\"background-color: #f4f4f4; padding: 12px; " +
                        "border-radius: 4px; font-family: Consolas, 'Courier New', monospace; " +
                        "font-size: 13px; line-height: 1.4; overflow-x: auto;\">");

                    // WHY: HTML-encode code content to preserve angle brackets, ampersands,
                    // etc. literally — code should never be interpreted as HTML.
                    html.Append(WebUtility.HtmlEncode(codeBlockContent.ToString().TrimEnd()));
                    html.AppendLine("</pre>");
                    codeBlockContent.Clear();
                    inCodeBlock = false;
                }
                else
                {
                    // Opening fence — close any open list before starting code block
                    CloseOpenLists(html, ref inUnorderedList, ref inOrderedList);
                    inCodeBlock = true;
                }
                continue;
            }

            if (inCodeBlock)
            {
                codeBlockContent.AppendLine(line);
                continue;
            }

            // --- Horizontal rules (--- or ***) ---
            // WHY: Check horizontal rules before heading detection because "---" on
            // its own line is a horizontal rule, not a heading-related syntax.
            if (HorizontalRuleRegex().IsMatch(line))
            {
                CloseOpenLists(html, ref inUnorderedList, ref inOrderedList);
                html.AppendLine("<hr style=\"border: none; border-top: 1px solid #ccc; " +
                    "margin: 16px 0;\" />");
                continue;
            }

            // --- Headings (# to ######) ---
            var headingMatch = HeadingRegex().Match(line);
            if (headingMatch.Success)
            {
                CloseOpenLists(html, ref inUnorderedList, ref inOrderedList);
                var level = headingMatch.Groups[1].Value.Length;
                var text = headingMatch.Groups[2].Value.Trim();
                text = ProcessInlineFormatting(text);

                // WHY: Each heading level gets a distinct font size to provide visual
                // hierarchy. Margins are generous because email clients sometimes
                // collapse margins unpredictably — explicit padding is more reliable.
                var fontSize = level switch
                {
                    1 => "24px",
                    2 => "20px",
                    3 => "18px",
                    4 => "16px",
                    5 => "14px",
                    _ => "13px"
                };
                html.AppendLine($"<h{level} style=\"{FontFamily} font-size: {fontSize}; " +
                    $"font-weight: bold; margin: 16px 0 8px 0;\">{text}</h{level}>");
                continue;
            }

            // --- Unordered list items (- item or * item) ---
            var ulMatch = UnorderedListItemRegex().Match(line);
            if (ulMatch.Success)
            {
                if (inOrderedList) { html.AppendLine("</ol>"); inOrderedList = false; }
                if (!inUnorderedList) { html.AppendLine("<ul style=\"margin: 8px 0; " +
                    "padding-left: 24px;\">"); inUnorderedList = true; }
                var text = ProcessInlineFormatting(ulMatch.Groups[1].Value.Trim());
                html.AppendLine($"<li style=\"{FontFamily} font-size: 14px; " +
                    $"margin: 4px 0;\">{text}</li>");
                continue;
            }

            // --- Ordered list items (1. item) ---
            var olMatch = OrderedListItemRegex().Match(line);
            if (olMatch.Success)
            {
                if (inUnorderedList) { html.AppendLine("</ul>"); inUnorderedList = false; }
                if (!inOrderedList) { html.AppendLine("<ol style=\"margin: 8px 0; " +
                    "padding-left: 24px;\">"); inOrderedList = true; }
                var text = ProcessInlineFormatting(olMatch.Groups[1].Value.Trim());
                html.AppendLine($"<li style=\"{FontFamily} font-size: 14px; " +
                    $"margin: 4px 0;\">{text}</li>");
                continue;
            }

            // --- Blank lines ---
            // WHY: Close any open lists when we encounter a blank line, because
            // markdown lists are terminated by blank lines. Then skip the blank
            // line itself — the paragraph spacing handles vertical gaps.
            if (string.IsNullOrWhiteSpace(line))
            {
                CloseOpenLists(html, ref inUnorderedList, ref inOrderedList);
                continue;
            }

            // --- Paragraphs (everything else) ---
            CloseOpenLists(html, ref inUnorderedList, ref inOrderedList);
            var paragraphText = ProcessInlineFormatting(line);
            html.AppendLine($"<p style=\"{FontFamily} font-size: 14px; " +
                $"line-height: 1.5; margin: 8px 0;\">{paragraphText}</p>");
        }

        // WHY: If the markdown ends without closing a code block or list, close
        // them now to produce valid HTML. Malformed input shouldn't break rendering.
        if (inCodeBlock)
        {
            html.Append("<pre style=\"background-color: #f4f4f4; padding: 12px; " +
                "border-radius: 4px; font-family: Consolas, 'Courier New', monospace; " +
                "font-size: 13px; line-height: 1.4; overflow-x: auto;\">");
            html.Append(WebUtility.HtmlEncode(codeBlockContent.ToString().TrimEnd()));
            html.AppendLine("</pre>");
        }
        CloseOpenLists(html, ref inUnorderedList, ref inOrderedList);

        return html.ToString().TrimEnd();
    }

    /// <summary>
    /// Full pipeline: substitute variables, then convert markdown to HTML.
    ///
    /// Returns the rendered HTML wrapped in an email-safe document structure,
    /// along with the content type ("HTML") for use in Graph API message bodies.
    /// </summary>
    public static (string Content, string ContentType) ProcessTemplate(
        string template, Dictionary<string, string> variables)
    {
        // WHY: Variable substitution runs BEFORE markdown conversion so that
        // variable values can contain markdown formatting if desired, but are
        // still HTML-escaped to prevent injection. The order matters:
        // 1. Substitute {{vars}} with HTML-escaped values
        // 2. Convert the resulting markdown to HTML
        var substituted = SubstituteVariables(template, variables);
        var bodyHtml = MarkdownToHtml(substituted);

        // WHY: Wrap in a full HTML document with a max-width container. The 600px
        // max-width is an email design standard — most email clients render in a
        // panel roughly this wide, and wider content gets clipped or triggers
        // horizontal scrolling in Outlook's reading pane.
        var fullHtml = "<!DOCTYPE html>\n<html>\n<head>" +
            "<meta charset=\"utf-8\" /></head>\n" +
            "<body style=\"margin: 0; padding: 16px; " +
            "background-color: #ffffff;\">\n" +
            $"<div style=\"max-width: 600px; {FontFamily}\">\n" +
            $"{bodyHtml}\n</div>\n</body>\n</html>";

        return (fullHtml, "HTML");
    }

    /// <summary>
    /// Processes inline markdown formatting: bold, italic, links, inline code.
    ///
    /// Applied to text within paragraphs, headings, and list items — but NOT
    /// inside code blocks, which are rendered verbatim.
    /// </summary>
    private static string ProcessInlineFormatting(string text)
    {
        // WHY: Order matters — process links first because link text may contain
        // bold/italic formatting, and we don't want the regex for bold/italic to
        // match inside URL syntax like [**text**](url).

        // Links: [text](url) → <a href="url">text</a>
        text = LinkRegex().Replace(text, match =>
        {
            var linkText = match.Groups[1].Value;
            var url = match.Groups[2].Value;
            return $"<a href=\"{url}\" style=\"color: #0563C1; " +
                $"text-decoration: underline;\">{linkText}</a>";
        });

        // WHY: Bold must be processed before italic because ** contains * — if we
        // processed single * first, the double ** would be partially consumed.

        // Bold: **text** → <strong>text</strong>
        text = BoldRegex().Replace(text, "<strong>$1</strong>");

        // Italic: *text* → <em>text</em>
        text = ItalicRegex().Replace(text, "<em>$1</em>");

        // Inline code: `text` → <code>text</code>
        // WHY: Inline code gets a subtle background to visually distinguish it from
        // surrounding text, matching what users expect from GitHub/markdown renderers.
        text = InlineCodeRegex().Replace(text,
            "<code style=\"background-color: #f4f4f4; padding: 2px 4px; " +
            "border-radius: 3px; font-family: Consolas, 'Courier New', monospace; " +
            "font-size: 13px;\">$1</code>");

        return text;
    }

    /// <summary>
    /// Closes any open list elements (ul/ol) and resets tracking flags.
    /// </summary>
    private static void CloseOpenLists(StringBuilder html,
        ref bool inUnorderedList, ref bool inOrderedList)
    {
        if (inUnorderedList) { html.AppendLine("</ul>"); inUnorderedList = false; }
        if (inOrderedList) { html.AppendLine("</ol>"); inOrderedList = false; }
    }

    // --- Source-generated regexes for NativeAOT compatibility ---
    // WHY: [GeneratedRegex] emits the regex as compiled IL at build time, avoiding
    // runtime interpretation. This is required for NativeAOT (no JIT) and also
    // faster for standard runtimes.

    // {{variableName}} — double-brace placeholder for template variables
    [GeneratedRegex(@"\{\{(\w+)\}\}")]
    private static partial Regex VariablePlaceholderRegex();

    // ``` — fenced code block delimiter (with optional language specifier)
    [GeneratedRegex(@"^```")]
    private static partial Regex FencedCodeBlockRegex();

    // --- or *** or ___ (3+ chars) — markdown horizontal rule
    [GeneratedRegex(@"^(\s*[-*_]\s*){3,}$")]
    private static partial Regex HorizontalRuleRegex();

    // # Heading — ATX-style heading with 1-6 hash marks
    [GeneratedRegex(@"^(#{1,6})\s+(.+)$")]
    private static partial Regex HeadingRegex();

    // - item or * item — unordered list entry
    [GeneratedRegex(@"^[-*]\s+(.+)$")]
    private static partial Regex UnorderedListItemRegex();

    // 1. item — ordered list entry (any number prefix)
    [GeneratedRegex(@"^\d+\.\s+(.+)$")]
    private static partial Regex OrderedListItemRegex();

    // [text](url) — markdown link
    [GeneratedRegex(@"\[([^\]]+)\]\(([^)]+)\)")]
    private static partial Regex LinkRegex();

    // **text** — bold (double asterisks)
    [GeneratedRegex(@"\*\*(.+?)\*\*")]
    private static partial Regex BoldRegex();

    // *text* — italic (single asterisks, but not double)
    // WHY: Negative lookbehind/lookahead for * ensures we don't match the inner
    // portion of a **bold** span as italic.
    [GeneratedRegex(@"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)")]
    private static partial Regex ItalicRegex();

    // `text` — inline code (single backticks, not triple)
    // WHY: Negative lookbehind/lookahead for ` prevents matching inside ``` fences.
    [GeneratedRegex(@"(?<!`)`([^`]+)`(?!`)")]
    private static partial Regex InlineCodeRegex();
}
