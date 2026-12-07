using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.M365Tool.Native.Contracts;

namespace Microsoft.M365Tool.Native.Outlook;

internal sealed partial class NativeReader
{
    private async Task<JsonObject> GetConversationAsync(NativeRequest request, CancellationToken ct)
    {
        var seed = await GetItemAsync(request.ItemId!, false, true, ct);
        var conversationId = seed.Object("ConversationId").Text("Id");
        if (conversationId.Length == 0)
            throw new NativeException("NATIVE_CONVERSATION", "The selected message has no native conversation identity.");
        var maximum = request.MaxItems ?? 100;
        var result = await ReadAsync("GetConversationItems", new JsonObject
        {
            ["__type"] = "GetConversationItemsRequest:#Exchange",
            ["ShapeName"] = "ItemPart",
            ["MaxItemsToReturn"] = maximum,
            ["MailboxScope"] = "PrimaryOnly",
            ["SortOrder"] = "DateOrderDescending",
            ["Conversations"] = new JsonArray(new JsonObject
            {
                ["__type"] = "ConversationRequestType:#Exchange",
                ["ConversationId"] = Id("ItemId", conversationId), ["SyncState"] = ""
            })
        }, ct);
        var conversation = result.Object("Conversation");
        if (conversation.Object("ConversationId").Text("Id") != conversationId ||
            conversation.Object("ConversationNodes").ValueKind != JsonValueKind.Array)
            throw new NativeException("NATIVE_CONVERSATION", "Exchange returned an unexpected conversation or omitted its nodes.");
        var items = conversation.Object("ConversationNodes").Items()
            .SelectMany(node => node.Object("Items").Items()).ToArray();
        if (items.Any(item => item.Object("ConversationId").Text("Id") != conversationId) ||
            !items.Any(item => item.Object("ItemId").Text("Id") == seed.Object("ItemId").Text("Id")))
            throw new NativeException("NATIVE_CONVERSATION", "The response did not contain the selected conversation and seed message.");
        var unique = items.DistinctBy(item => item.Object("ItemId").Text("Id")).ToArray();
        var fullItems = new List<JsonElement>();
        foreach (var batch in unique.Chunk(25))
        {
            var expected = batch.Select(item => item.Object("ItemId").Text("Id")).ToHashSet(StringComparer.Ordinal);
            var details = await ReadAsync("GetItem", new JsonObject
            {
                ["__type"] = "GetItemRequest:#Exchange", ["ItemShape"] = MessageShape(true, request.Plain),
                ["ItemIds"] = new JsonArray(expected.Select(id => (JsonNode)Id("ItemId", id)).ToArray())
            }, ct, allowMultiple: true);
            foreach (var item in details.Items())
            {
                if (!expected.Remove(item.Object("ItemId").Text("Id")) ||
                    item.Object("ConversationId").Text("Id") != conversationId)
                    throw new NativeException("NATIVE_CONVERSATION", "A conversation body returned an unexpected item or identity.");
                fullItems.Add(item);
            }
            if (expected.Count != 0)
                throw new NativeException("NATIVE_CONVERSATION", "Exchange omitted a requested conversation body.");
        }
        var messages = fullItems.Select(MapMessage).OrderBy(message =>
            message["sentDateTime"]?.GetValue<string>() ?? message["receivedDateTime"]?.GetValue<string>(), StringComparer.Ordinal);
        return new JsonObject
        {
            ["conversationId"] = conversationId,
            ["messages"] = new JsonArray(messages.Cast<JsonNode>().ToArray()),
            ["complete"] = items.Length < maximum,
            ["itemLimit"] = maximum, ["mailboxScope"] = "PrimaryOnly",
            ["coverage"] = "Server conversation across primary-mailbox folders; archive mailboxes and attachment binaries are not included."
        };
    }
}
