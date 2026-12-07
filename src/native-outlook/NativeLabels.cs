using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace Microsoft.M365Tool.Native.Outlook;

/// <summary>
/// Microsoft Purview (MIP) sensitivity labels of a message, read from the msip_labels named property that Office
/// clients stamp into the InternetHeaders property set, e.g.
/// <c>MSIP_Label_&lt;guid&gt;_Enabled=true; MSIP_Label_&lt;guid&gt;_Name=Highly Confidential; ...</c>.
/// </summary>
internal static partial class NativeLabels
{
    // WHY: the property value is attacker-influenced header text from any sender, so parsing is bounded and only the
    // label id, its display name and a derived flag leave the module; the raw value never does.
    private const int MaxValueLength = 16 * 1024;

    [GeneratedRegex(@"MSIP_Label_([0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12})_([A-Za-z]+)=([^;]*)",
        RegexOptions.CultureInvariant)]
    private static partial Regex Entry();

    /// <summary>The extended property URI that asks Exchange for msip_labels in a GetItem shape.</summary>
    public static JsonObject Property() => new()
    {
        ["__type"] = "ExtendedPropertyUri:#Exchange", ["DistinguishedPropertySetId"] = "InternetHeaders",
        ["PropertyName"] = "msip_labels", ["PropertyType"] = "String"
    };

    /// <summary>The msip_labels value of an Exchange item, or null when the item carries none.</summary>
    public static string? Value(JsonElement item)
    {
        foreach (var property in item.Object("ExtendedProperty").Items())
        {
            if (property.Object("ExtendedFieldURI").Text("PropertyName").Equals("msip_labels", StringComparison.OrdinalIgnoreCase))
                return property.TextOrNull("Value");
        }
        return null;
    }

    /// <summary>{id, name, isHighlyConfidential} for the enabled label, or null when none is enabled.</summary>
    public static JsonObject? Parse(string? value)
    {
        if (string.IsNullOrWhiteSpace(value) || value.Length > MaxValueLength) return null;
        var labels = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);
        foreach (Match match in Entry().Matches(value))
        {
            if (!labels.TryGetValue(match.Groups[1].Value, out var fields))
                labels[match.Groups[1].Value] = fields = new(StringComparer.OrdinalIgnoreCase);
            fields[match.Groups[2].Value] = match.Groups[3].Value.Trim();
        }
        var enabled = labels.Where(pair => pair.Value.TryGetValue("Enabled", out var flag) &&
            flag.Equals("true", StringComparison.OrdinalIgnoreCase)).ToList();
        if (enabled.Count == 0) return null;

        // WHY: a message can carry a parent and a sublabel; the named one is the one a reader recognizes, and the
        // ordinal tie-break keeps the choice deterministic for consumers that compare captures over time.
        var chosen = enabled.OrderByDescending(pair => pair.Value.ContainsKey("Name"))
            .ThenBy(pair => pair.Key, StringComparer.OrdinalIgnoreCase).First();
        var name = chosen.Value.GetValueOrDefault("Name");
        return new JsonObject
        {
            ["id"] = chosen.Key.ToLowerInvariant(),
            ["name"] = string.IsNullOrEmpty(name) ? null : name,
            ["isHighlyConfidential"] = enabled.Any(pair => IsHighlyConfidential(pair.Value.GetValueOrDefault("Name")))
        };
    }

    // WHY: label taxonomies nest Highly Confidential sublabels ("Highly Confidential\Project X"); matching the
    // display name covers them without hard-coding tenant label GUIDs that differ between organizations.
    internal static bool IsHighlyConfidential(string? name) =>
        name is not null && name.Contains("Highly Confidential", StringComparison.OrdinalIgnoreCase);
}
