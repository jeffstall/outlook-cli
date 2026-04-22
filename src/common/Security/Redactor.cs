using System.Text;
using System.Text.RegularExpressions;

namespace Microsoft.M365Tool.Common.Security;

/// <summary>
/// PII redaction engine for outlook-cli.
///
/// Detects and replaces personally identifiable information (PII) in text with
/// tokenized placeholders. Primary use case: piping email content to LLM agents
/// to prevent leaking sensitive data.
///
/// CROSS-RUNTIME PARITY: C# equivalent of src/node/security/redactor.js. Both
/// implementations use identical regex patterns, token format, and processing
/// order so that redacted output is interchangeable between runtimes.
///
/// TOKEN FORMAT: **REDACTED-{N}:{type}**
///   Examples: **REDACTED-1:email**, **REDACTED-2:phone**, **REDACTED-3:cc**
///
/// WHY IN-MEMORY ONLY (never persisted):
///   The token-to-original mapping contains the actual PII. Writing it to disk
///   would defeat the purpose of redaction. The mapping lives only as long as
///   the Redactor instance — once disposed, original values are unrecoverable.
///
/// WHY REGEX (not ML/NER models):
///   Zero external dependencies, deterministic results, fast execution, and no
///   model files to distribute. Regex is sufficient for structured PII (emails,
///   phone numbers, card numbers). Names and physical addresses are NOT redacted
///   — too many false positives without NER models.
///
/// WHY DETERMINISTIC (same input → same token within a session):
///   If the same email appears 5 times in a message body, it gets the same token
///   ID everywhere. This preserves text structure for LLM analysis — the LLM can
///   see "REDACTED-1:email sent a reply to REDACTED-2:email" and reason about
///   communication patterns without knowing the actual addresses.
/// </summary>
public sealed partial class Redactor
{
    // WHY bidirectional maps: forward map deduplicates (same PII → same token),
    // reverse map enables reconstruction. Both needed for round-trip fidelity.
    private readonly Dictionary<string, string> _forwardMap = new(); // original → token
    private readonly Dictionary<string, string> _reverseMap = new(); // token → original
    private int _nextId = 1;

    /// <summary>
    /// Redact PII from text. Returns redacted text with **REDACTED-N:type** tokens.
    /// </summary>
    public RedactionResult Redact(string? text)
    {
        if (string.IsNullOrEmpty(text))
            return new RedactionResult("", new Dictionary<string, string>(), new Dictionary<string, int>());

        var stats = new Dictionary<string, int>();
        var result = text;

        // WHY PRIORITY ORDER MATTERS: patterns are applied sequentially — earlier
        // patterns take precedence. Email is first because email addresses contain
        // digit sequences that look like phone numbers or IPs. Once an email is
        // tokenized, its digits won't trigger false positives in later patterns.
        // This order matches redactor.js.
        result = ProcessPattern(result, EmailPattern(), "email", stats);
        result = ProcessPattern(result, CreditCardPattern(), "cc", stats, ValidateCreditCard);
        result = ProcessPattern(result, SsnPattern(), "ssn", stats, ValidateSsn);
        result = ProcessPattern(result, PhonePattern(), "phone", stats);
        result = ProcessPattern(result, IpPattern(), "ip", stats, ValidateIp);
        result = ProcessPattern(result, GitHubTokenPattern(), "key", stats);
        result = ProcessPattern(result, AwsKeyPattern(), "key", stats);

        return new RedactionResult(result, new Dictionary<string, string>(_reverseMap), stats);
    }

    /// <summary>
    /// Reconstruct original text from redacted text using the internal mapping.
    ///
    /// WHY ROUND-TRIP RECONSTRUCTION: after an LLM processes redacted text and
    /// returns a response, the CLI restores original values before displaying to
    /// the user. Simple string.Replace on each token → original achieves this
    /// without positional tracking. Works because the token format
    /// (**REDACTED-N:type**) never appears in natural text.
    /// </summary>
    public string Reconstruct(string? redactedText)
    {
        if (string.IsNullOrEmpty(redactedText)) return "";

        var result = redactedText;
        foreach (var (token, original) in _reverseMap)
        {
            result = result.Replace(token, original);
        }
        return result;
    }

    /// <summary>Get the current token-to-original mapping as a dictionary.</summary>
    public Dictionary<string, string> GetMapping() => new(_reverseMap);

    /// <summary>
    /// Map a PII value to a stable token. Returns existing token if the value
    /// was already seen (deterministic deduplication).
    /// </summary>
    private string Tokenize(string value, string type)
    {
        if (_forwardMap.TryGetValue(value, out var existing))
            return existing;

        // WHY this token format: double-asterisks + uppercase make tokens visually
        // obvious in output. The N:type suffix lets consumers know both the category
        // and unique identity without accessing the mapping.
        var token = $"**REDACTED-{_nextId}:{type}**";
        _forwardMap[value] = token;
        _reverseMap[token] = value;
        _nextId++;
        return token;
    }

    private string ProcessPattern(string input, Regex pattern, string type,
        Dictionary<string, int> stats, Func<string, bool>? validator = null)
    {
        return pattern.Replace(input, match =>
        {
            // WHY optional validator: regex alone can't distinguish valid structured
            // data from false positives. Validators (Luhn for CC, area code for SSN,
            // range check for IP) eliminate common false matches.
            if (validator != null && !validator(match.Value))
                return match.Value;

            var token = Tokenize(match.Value, type);
            stats[type] = stats.GetValueOrDefault(type) + 1;
            return token;
        });
    }

    // ── Validators ────────────────────────────────────────────────────

    /// <summary>
    /// Validate credit card numbers using the Luhn algorithm (ISO/IEC 7812-1).
    /// WHY LUHN: eliminates ~90% of random digit sequences that match the CC regex.
    /// All major card networks (Visa, MC, Amex, Discover) require valid Luhn checksums.
    /// Without this, any 13-19 digit number in email body text would be redacted.
    /// </summary>
    private static bool ValidateCreditCard(string match)
    {
        var digits = match.Replace("-", "").Replace(" ", "");
        if (digits.Length < 13 || digits.Length > 19) return false;

        // Luhn checksum: double every second digit from the right, subtract 9
        // if result > 9, sum all digits — valid if sum is divisible by 10.
        int sum = 0;
        bool alternate = false;
        for (int i = digits.Length - 1; i >= 0; i--)
        {
            int n = digits[i] - '0';
            if (alternate) { n *= 2; if (n > 9) n -= 9; }
            sum += n;
            alternate = !alternate;
        }
        return sum % 10 == 0;
    }

    /// <summary>
    /// Validate US Social Security Numbers by area number rules.
    /// WHY AREA VALIDATION: SSA never issues area codes 000, 666, or 900-999.
    /// Without this check, any XXX-XX-XXXX digit pattern would be redacted,
    /// including dates formatted as 123-45-6789 or version strings.
    /// </summary>
    private static bool ValidateSsn(string match)
    {
        var area = int.Parse(match[..3]);
        return area != 0 && area != 666 && area < 900;
    }

    /// <summary>
    /// Validate IPv4 addresses — exclude broadcast (255.255.255.255) and
    /// unspecified (0.0.0.0) which are infrastructure addresses, not PII.
    /// </summary>
    private static bool ValidateIp(string match)
    {
        var parts = match.Split('.').Select(int.Parse).ToArray();
        return !(parts.All(p => p == 0) || parts.All(p => p == 255));
    }

    // ── Source-generated regex patterns ──────────────────────────────────────────
    //
    // WHY [GeneratedRegex] (not new Regex()): source-generated regex compiles
    // patterns at build time into IL. This avoids runtime compilation via
    // Reflection.Emit (incompatible with NativeAOT/trimming) and eliminates
    // the first-use JIT penalty. Requires the class to be `partial`.

    // Email: simplified RFC 5322 — local@domain.tld. Avoids matching CSS
    // selectors, URLs, or code references. Matches redactor.js EmailPattern.
    [GeneratedRegex(@"\b[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}\b")]
    private static partial Regex EmailPattern();

    // Credit cards: Visa (4xxx), Mastercard (51-55xx), Amex (34/37xx),
    // Discover (6011/65xx). Allows spaces or dashes between digit groups.
    // WHY prefix matching: reduces false positives from arbitrary digit runs.
    [GeneratedRegex(@"\b(?:4[0-9]{3}|5[1-5][0-9]{2}|3[47][0-9]{2}|6(?:011|5[0-9]{2}))[- ]?[0-9]{4}[- ]?[0-9]{4}[- ]?[0-9]{1,7}\b")]
    private static partial Regex CreditCardPattern();

    // US Social Security Numbers: XXX-XX-XXXX format with dashes required.
    // WHY dashes required: without them, any 9-digit number would match.
    [GeneratedRegex(@"\b[0-9]{3}-[0-9]{2}-[0-9]{4}\b")]
    private static partial Regex SsnPattern();

    // US phone numbers: optional +1 country code, area code in parens or
    // plain, 7-digit local number. WHY [2-9] for area code: NANP area codes
    // never start with 0 or 1, reducing false positives from random digits.
    [GeneratedRegex(@"(?:\+?1[-.\s]?)?\(?[2-9][0-9]{2}\)?[-.\s]?[0-9]{3}[-.\s]?[0-9]{4}\b")]
    private static partial Regex PhonePattern();

    // IPv4 addresses: four octets 0-255 separated by dots.
    [GeneratedRegex(@"\b(?:(?:25[0-5]|2[0-4][0-9]|[01]?[0-9][0-9]?)\.){3}(?:25[0-5]|2[0-4][0-9]|[01]?[0-9][0-9]?)\b")]
    private static partial Regex IpPattern();

    // GitHub personal access tokens: ghp_ (classic), gho_ (OAuth), ghu_
    // (user-to-server), ghs_ (server-to-server), ghr_ (refresh). 36-255
    // chars of alphanumeric + underscore after the prefix.
    [GeneratedRegex(@"\b(?:ghp|gho|ghu|ghs|ghr)_[A-Za-z0-9_]{36,255}\b")]
    private static partial Regex GitHubTokenPattern();

    // AWS access key IDs: always start with "AKIA" followed by 16 uppercase
    // alphanumeric chars. Short and distinctive — low false-positive rate.
    [GeneratedRegex(@"\bAKIA[0-9A-Z]{16}\b")]
    private static partial Regex AwsKeyPattern();
}

/// <summary>
/// Result of a redaction operation.
///
/// WHY a record (not a class): records provide value equality, which makes test
/// assertions simpler — you can compare entire results without custom comparers.
/// The immutable nature also prevents accidental mutation of the mapping after
/// redaction is complete.
/// </summary>
public record RedactionResult(
    string Redacted,
    Dictionary<string, string> Mapping,
    Dictionary<string, int> Stats
);
