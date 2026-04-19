using System.Text;
using System.Text.RegularExpressions;

namespace Microsoft.M365Tool.Common.Security;

/// <summary>
/// PII redaction engine for outlook-cli.
/// Detects and replaces personally identifiable information with tokenized placeholders.
/// Token mapping is in-memory only — NEVER persisted to disk.
/// </summary>
public sealed partial class Redactor
{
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

        // Process patterns in priority order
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

    private string Tokenize(string value, string type)
    {
        if (_forwardMap.TryGetValue(value, out var existing))
            return existing;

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
            if (validator != null && !validator(match.Value))
                return match.Value;

            var token = Tokenize(match.Value, type);
            stats[type] = stats.GetValueOrDefault(type) + 1;
            return token;
        });
    }

    // ── Validators ────────────────────────────────────────────────────

    private static bool ValidateCreditCard(string match)
    {
        var digits = match.Replace("-", "").Replace(" ", "");
        if (digits.Length < 13 || digits.Length > 19) return false;

        // Luhn check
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

    private static bool ValidateSsn(string match)
    {
        var area = int.Parse(match[..3]);
        return area != 0 && area != 666 && area < 900;
    }

    private static bool ValidateIp(string match)
    {
        var parts = match.Split('.').Select(int.Parse).ToArray();
        return !(parts.All(p => p == 0) || parts.All(p => p == 255));
    }

    // ── Source-generated regex patterns (NativeAOT compatible) ─────

    [GeneratedRegex(@"\b[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}\b")]
    private static partial Regex EmailPattern();

    [GeneratedRegex(@"\b(?:4[0-9]{3}|5[1-5][0-9]{2}|3[47][0-9]{2}|6(?:011|5[0-9]{2}))[- ]?[0-9]{4}[- ]?[0-9]{4}[- ]?[0-9]{1,7}\b")]
    private static partial Regex CreditCardPattern();

    [GeneratedRegex(@"\b[0-9]{3}-[0-9]{2}-[0-9]{4}\b")]
    private static partial Regex SsnPattern();

    [GeneratedRegex(@"(?:\+?1[-.\s]?)?\(?[2-9][0-9]{2}\)?[-.\s]?[0-9]{3}[-.\s]?[0-9]{4}\b")]
    private static partial Regex PhonePattern();

    [GeneratedRegex(@"\b(?:(?:25[0-5]|2[0-4][0-9]|[01]?[0-9][0-9]?)\.){3}(?:25[0-5]|2[0-4][0-9]|[01]?[0-9][0-9]?)\b")]
    private static partial Regex IpPattern();

    [GeneratedRegex(@"\b(?:ghp|gho|ghu|ghs|ghr)_[A-Za-z0-9_]{36,255}\b")]
    private static partial Regex GitHubTokenPattern();

    [GeneratedRegex(@"\bAKIA[0-9A-Z]{16}\b")]
    private static partial Regex AwsKeyPattern();
}

/// <summary>Result of a redaction operation.</summary>
public record RedactionResult(
    string Redacted,
    Dictionary<string, string> Mapping,
    Dictionary<string, int> Stats
);
