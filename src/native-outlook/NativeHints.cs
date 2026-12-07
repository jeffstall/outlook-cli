using System.Text.Json;
using System.Text.Json.Nodes;

namespace Microsoft.M365Tool.Native.Outlook;

/// <summary>
/// Read-only classification hints of a mail item or calendar event: the user's Outlook categories, its importance,
/// its sensitivity (private, personal, confidential) and the Focused Inbox classification (Focused or Other).
/// Consumers use them to tell work from social or personal content; nothing here is ever written back.
/// </summary>
internal static class NativeHints
{
    // WHY: categories, importance, sensitivity and the Focused Inbox verdict are ordinary properties of the OWA
    // item schema, so asking for them in the same FindItem or GetItem shape costs no extra round trip and needs no
    // permission beyond the existing read. Validated read-only against a real mailbox (Focused and Other came back).
    public static readonly string[] MailFields = ["Categories", "Importance", "Sensitivity", "InferenceClassification"];

    // WHY: calendar items carry the user's categories and the private flag; Focused Inbox does not apply to them.
    public static readonly string[] EventFields = ["Categories", "Sensitivity"];

    // WHY: categories are user-typed names; bounding their count and length keeps one odd item from inflating every
    // capture that carries it, while still covering any realistic categorization.
    private const int MaxCategories = 25;
    private const int MaxCategoryLength = 255;

    /// <summary>
    /// Adds categories, sensitivity and inferenceClassification to a mapped message or event, each only when
    /// Exchange returned a meaningful value: no categories, Normal sensitivity and an unclassified item leave the
    /// keys out, so most items keep exactly their previous JSON shape.
    /// </summary>
    public static void Apply(JsonElement item, JsonObject target)
    {
        var categories = Categories(item);
        if (categories.Count > 0) target["categories"] = categories;
        var sensitivity = Sensitivity(item);
        if (sensitivity is not null) target["sensitivity"] = sensitivity;
        var inference = Inference(item);
        if (inference is not null) target["inferenceClassification"] = inference;
    }

    /// <summary>The item's category names, trimmed, de-duplicated and bounded.</summary>
    public static JsonArray Categories(JsonElement item)
    {
        var names = item.Object("Categories").Items()
            .Where(value => value.ValueKind == JsonValueKind.String)
            .Select(value => value.GetString()!.Trim())
            .Where(name => name.Length is > 0 and <= MaxCategoryLength && !name.Any(char.IsControl))
            .Distinct(StringComparer.OrdinalIgnoreCase).Take(MaxCategories);
        return new JsonArray(names.Select(name => (JsonNode)name).ToArray());
    }

    /// <summary>"private", "personal" or "confidential"; null for Normal or an unrecognized value.</summary>
    public static string? Sensitivity(JsonElement item) => item.Text("Sensitivity") switch
    {
        "Private" => "private", "Personal" => "personal", "Confidential" => "confidential", _ => null
    };

    /// <summary>"focused" or "other"; null when Exchange did not classify the item (most folders but the Inbox).</summary>
    public static string? Inference(JsonElement item) => item.Text("InferenceClassification") switch
    {
        "Focused" => "focused", "Other" => "other", _ => null
    };
}
