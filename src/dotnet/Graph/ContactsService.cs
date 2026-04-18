/// <summary>
/// Contact search — Graph API wrappers.
///
/// DUAL-SOURCE STRATEGY: We search two separate Graph APIs and merge results:
///   1. /contacts — the user's personal contacts (Outlook address book).
///      Uses $filter with startswith() because /contacts doesn't support $search.
///   2. /people — relevance-ranked results from the Global Address List (GAL)
///      and recent communication history. Uses $search (KQL).
///
/// Why both? Personal contacts give the user's curated address book; People API
/// gives the full org directory plus ML-ranked relevance. Neither alone is sufficient.
///
/// IMPORTANT: The People API (/people) requires the People.Read scope, which is
/// only available for work/school (Azure AD) accounts. Personal Microsoft accounts
/// will get a 403 here — we catch and continue so the command still returns
/// personal contacts.
///
/// Results are tagged with a "source" property ("contacts" or "people") so the UI
/// can show where each result came from.
/// </summary>

using System.Text.Json;
using Microsoft.M365Tool.Cli;

namespace Microsoft.M365Tool.Cli.Graph;

public static class ContactsService
{
    /// <summary>
    /// Search contacts across personal contacts and the People API (GAL).
    ///
    /// Order of operations:
    ///   1. Query /contacts with $filter (personal address book)
    ///   2. Query /people with $search (org directory + relevance)
    ///   3. Merge and deduplicate by primary email address (case-insensitive)
    /// </summary>
    /// <param name="client">Graph API client with UserPath.</param>
    /// <param name="query">Search string (name prefix or keyword).</param>
    /// <param name="top">Maximum results per source (default: 25).</param>
    /// <returns>Deduplicated contacts as a JsonElement array.</returns>
    public static async Task<List<JsonElement>> SearchContactsAsync(
        GraphClient client, string query, int top = 25)
    {
        var results = new List<(JsonElement Element, string Source)>();

        // Source 1: Personal contacts — $filter with startswith on name fields
        // Graph endpoint: GET {userPath}/contacts?$filter=startswith(...)
        try
        {
            var encodedQuery = Uri.EscapeDataString(query);
            var contactsPath = $"{client.UserPath}/contacts" +
                $"?$filter=startswith(displayName,'{encodedQuery}') or " +
                $"startswith(givenName,'{encodedQuery}') or " +
                $"startswith(surname,'{encodedQuery}')" +
                $"&$top={top}&$select=id,displayName,emailAddresses,companyName,jobTitle,mobilePhone,businessPhones";

            var contactsResponse = await client.GetAsync(contactsPath);
            if (contactsResponse.HasValue)
            {
                var value = contactsResponse.Value;
                if (value.ValueKind == JsonValueKind.Array)
                {
                    foreach (var c in value.EnumerateArray())
                        results.Add((c.Clone(), "contacts"));
                }
                else if (value.TryGetProperty("value", out var arr) && arr.ValueKind == JsonValueKind.Array)
                {
                    foreach (var c in arr.EnumerateArray())
                        results.Add((c.Clone(), "contacts"));
                }
            }
        }
        catch
        {
            // Personal contacts search may fail for some account types; continue
        }

        // Source 2: People API — relevance-ranked from GAL + communication history
        // Graph endpoint: GET {userPath}/people?$search="..."
        try
        {
            var peoplePath = $"{client.UserPath}/people" +
                $"?$search=\"{Uri.EscapeDataString(query)}\"" +
                $"&$top={top}&$select=id,displayName,emailAddresses,companyName,jobTitle,department";

            var peopleResponse = await client.GetAsync(peoplePath);
            if (peopleResponse.HasValue)
            {
                var value = peopleResponse.Value;
                if (value.ValueKind == JsonValueKind.Array)
                {
                    foreach (var p in value.EnumerateArray())
                        results.Add((p.Clone(), "people"));
                }
                else if (value.TryGetProperty("value", out var arr) && arr.ValueKind == JsonValueKind.Array)
                {
                    foreach (var p in arr.EnumerateArray())
                        results.Add((p.Clone(), "people"));
                }
            }
        }
        catch
        {
            // People API requires People.Read scope — unavailable for personal accounts
        }

        // Deduplicate by primary email address (case-insensitive).
        // Personal contacts are added first, so they win on duplicates — the user's
        // own contact data takes precedence over GAL entries.
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var deduplicated = new List<JsonElement>();

        foreach (var (element, source) in results)
        {
            string? email = null;
            if (element.TryGetProperty("emailAddresses", out var emailProp) &&
                emailProp.ValueKind == JsonValueKind.Array)
            {
                var first = emailProp.EnumerateArray().FirstOrDefault();
                if (first.ValueKind == JsonValueKind.Object &&
                    first.TryGetProperty("address", out var addrProp))
                {
                    email = addrProp.GetString();
                }
            }

            if (string.IsNullOrEmpty(email) || !seen.Add(email))
                continue;

            // Add source field to the element by creating a new object
            using var doc = JsonDocument.Parse(element.GetRawText());
            var dict = JsonSerializer.Deserialize(element.GetRawText(), OutlookCliJsonContext.Default.DictionaryStringJsonElement)
                ?? new Dictionary<string, JsonElement>();

            dict["source"] = JsonDocument.Parse($"\"{source}\"").RootElement.Clone();
            var enrichedJson = JsonSerializer.Serialize(dict, OutlookCliJsonContext.Default.DictionaryStringJsonElement);
            var enriched = JsonSerializer.Deserialize(enrichedJson, OutlookCliJsonContext.Default.JsonElement);
            deduplicated.Add(enriched);
        }

        return deduplicated;
    }
}
