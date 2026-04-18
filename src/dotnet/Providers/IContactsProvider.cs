using System.Text.Json;

namespace Microsoft.M365Tool.Cli.Providers;

/// <summary>
/// Abstraction for contacts search.
///
/// WHY THIS INTERFACE: Same rationale as IMailProvider — allows the CLI to work with
/// either Graph API or COM Bridge without knowing which backend is active.
/// </summary>
public interface IContactsProvider
{
    /// <summary>Search contacts across personal contacts and directory (GAL).</summary>
    Task<List<JsonElement>> SearchContactsAsync(string query, int top = 25);
}
