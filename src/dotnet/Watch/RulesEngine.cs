using System.Text.Json;

namespace Microsoft.M365Tool.Cli.Watch;

/// <summary>
/// Evaluates watch rules against incoming mail or calendar events.
///
/// WHY AND LOGIC (not OR):
///   All conditions in a rule must match for the rule to fire. This is the safer default —
///   OR logic would cause unexpected action execution when only one condition matches.
///   Users who want OR behavior can create multiple rules with one condition each.
///
/// WHY EMPTY CONDITIONS MATCH ALL:
///   A rule with no conditions is a "catch-all" — useful for default actions like
///   "mark all new messages as read" or "log all calendar changes". This is intentional,
///   not a bug, and matches the Node.js implementation behavior.
///
/// WHY UNKNOWN CONDITIONS SILENTLY PASS (return true):
///   Forward compatibility. If a newer version of the config format adds new condition types,
///   an older binary won't reject the entire rule. Instead, it evaluates the conditions it
///   knows about and ignores the rest. This prevents watch configs from breaking on downgrade.
/// </summary>
public static class RulesEngine
{
    /// <summary>
    /// Evaluate all rules against an event and return matched rules.
    /// </summary>
    public static List<WatchRule> EvaluateRules(JsonElement eventData, string resourceType, List<WatchRule> rules)
    {
        var matched = new List<WatchRule>();
        foreach (var rule in rules)
        {
            if (MatchesConditions(eventData, resourceType, rule.Conditions))
                matched.Add(rule);
        }
        return matched;
    }

    /// <summary>
    /// Check if an event matches all conditions in a rule (AND logic).
    /// </summary>
    public static bool MatchesConditions(JsonElement eventData, string resourceType,
        Dictionary<string, JsonElement> conditions)
    {
        if (conditions == null || conditions.Count == 0)
            return true; // Empty conditions = match all

        foreach (var (key, value) in conditions)
        {
            if (!MatchCondition(eventData, resourceType, key, value))
                return false;
        }
        return true;
    }

    private static bool MatchCondition(JsonElement eventData, string resourceType, string conditionKey, JsonElement conditionValue)
    {
        switch (conditionKey.ToLowerInvariant())
        {
            // Mail conditions
            case "from":
                return MatchExactEmail(eventData, "from", conditionValue.GetString() ?? "");
            case "from_contains":
                return MatchContainsEmail(eventData, "from", conditionValue.GetString() ?? "");
            case "subject_contains":
                return MatchContains(eventData, "subject", conditionValue.GetString() ?? "");
            case "has_attachments":
                return MatchBoolean(eventData, "hasAttachments", conditionValue.GetBoolean());
            case "is_read":
                return MatchBoolean(eventData, "isRead", conditionValue.GetBoolean());
            case "importance":
                return MatchString(eventData, "importance", conditionValue.GetString() ?? "");

            // Calendar conditions
            case "is_cancelled":
                return MatchBoolean(eventData, "isCancelled", conditionValue.GetBoolean());
            case "starts_within_minutes":
                return MatchStartsWithin(eventData, conditionValue.GetInt32());

            default:

                // Unknown conditions are silently ignored (don't fail the rule)
                return true;
        }
    }

    private static bool MatchExactEmail(JsonElement data, string fieldPath, string expected)
    {
        var email = ExtractEmail(data, fieldPath);
        return email != null && email.Equals(expected, StringComparison.OrdinalIgnoreCase);
    }

    private static bool MatchContainsEmail(JsonElement data, string fieldPath, string substring)
    {
        var email = ExtractEmail(data, fieldPath);
        if (email == null) return false;
        return email.Contains(substring, StringComparison.OrdinalIgnoreCase);
    }

    private static bool MatchContains(JsonElement data, string field, string substring)
    {
        if (data.TryGetProperty(field, out var prop) && prop.ValueKind == JsonValueKind.String)
        {
            var value = prop.GetString() ?? "";
            return value.Contains(substring, StringComparison.OrdinalIgnoreCase);
        }
        return false;
    }

    private static bool MatchBoolean(JsonElement data, string field, bool expected)
    {
        if (data.TryGetProperty(field, out var prop) &&
            (prop.ValueKind == JsonValueKind.True || prop.ValueKind == JsonValueKind.False))
        {
            return prop.GetBoolean() == expected;
        }
        return false;
    }

    private static bool MatchString(JsonElement data, string field, string expected)
    {
        if (data.TryGetProperty(field, out var prop) && prop.ValueKind == JsonValueKind.String)
        {
            return (prop.GetString() ?? "").Equals(expected, StringComparison.OrdinalIgnoreCase);
        }
        return false;
    }

    private static bool MatchStartsWithin(JsonElement data, int minutes)
    {
        if (data.TryGetProperty("start", out var startProp))
        {
            string? startStr = null;
            if (startProp.ValueKind == JsonValueKind.Object && startProp.TryGetProperty("dateTime", out var dt))
                startStr = dt.GetString();
            else if (startProp.ValueKind == JsonValueKind.String)
                startStr = startProp.GetString();

            if (startStr != null && DateTime.TryParse(startStr, out var startTime))
            {
                var diff = startTime - DateTime.UtcNow;
                return diff.TotalMinutes >= 0 && diff.TotalMinutes <= minutes;
            }
        }
        return false;
    }

    /// <summary>Extract email address from Graph's from/sender structure.</summary>
    private static string? ExtractEmail(JsonElement data, string fieldPath)
    {
        if (data.TryGetProperty(fieldPath, out var fromProp))
        {
            // Graph format: { "from": { "emailAddress": { "address": "..." } } }
            if (fromProp.TryGetProperty("emailAddress", out var emailAddr) &&
                emailAddr.TryGetProperty("address", out var addr))
            {
                return addr.GetString();
            }
        }
        return null;
    }
}
