using System.Text.Json;
using Microsoft.M365Tool.Cli.Graph;

namespace Microsoft.M365Tool.Cli.Providers;

/// <summary>
/// IContactsProvider implementation backed by Microsoft Graph API.
/// See GraphMailProvider.cs for the design rationale.
/// </summary>
public class GraphContactsProvider : IContactsProvider
{
    private readonly GraphClient _client;

    public GraphContactsProvider(GraphClient client)
    {
        _client = client;
    }

    public Task<List<JsonElement>> SearchContactsAsync(string query, int top = 25)
        => ContactsService.SearchContactsAsync(_client, query, top);
}
