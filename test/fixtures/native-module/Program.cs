using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.M365Tool.Native.Contracts;

// Synthetic stdio peer: exercises both real CLI transports without WAM, credentials or network access.
if (args is ["--stdio-lines"])
{
    var calls = 0;
    using var stream = Console.OpenStandardInput();
    while (await NativeJsonFrames.ReadAsync(stream, NativeProtocol.MaxRequestBytes, default) is { } frame)
    {
        var current = JsonSerializer.Deserialize(frame, NativeJsonContext.Default.NativeRequest)!;
        if (current.Account?.AccountId == "hang") await Task.Delay(Timeout.Infinite);

        // A slow-but-healthy response lets tests cancel the caller while the frame is in flight.
        if (current.Account?.AccountId == "slow") await Task.Delay(500);
        var sessionData = new JsonObject { ["processId"] = Environment.ProcessId, ["calls"] = ++calls };
        using var sessionDocument = JsonDocument.Parse(sessionData.ToJsonString());
        Console.WriteLine(JsonSerializer.Serialize(new NativeResponse(1, true, sessionDocument.RootElement.Clone(), null),
            NativeJsonContext.Default.NativeResponse));
    }
    return;
}
var input = await Console.In.ReadToEndAsync();
var request = JsonSerializer.Deserialize(input, NativeJsonContext.Default.NativeRequest)!;
if (request.Account?.AccountId == "hang")
{
    await Task.Delay(Timeout.Infinite);
    return;
}
if (request.Account?.AccountId == "oversize")
{
    Console.Write(new string('x', NativeProtocol.MaxResponseBytes + 1));
    return;
}
if (request.Account?.AccountId == "malformed")
{
    Console.Write("not a protocol response");
    return;
}
var binding = new NativeAccountBinding("fixture-account", "11111111-1111-1111-1111-111111111111",
    "22222222-2222-2222-2222-222222222222", "fixture@example.test");
JsonObject Message(string id) => new()
{
    ["id"] = id, ["subject"] = "Synthetic native mail", ["isRead"] = false,
    ["hasAttachments"] = true,
    ["from"] = new JsonObject { ["emailAddress"] = new JsonObject { ["name"] = "Fixture", ["address"] = "fixture@example.test" } },
    ["body"] = new JsonObject { ["contentType"] = request.Plain ? "text" : "html", ["content"] = "Synthetic body" },
    ["receivedDateTime"] = "2026-01-02T03:04:05Z"
};
JsonNode? data = request.Operation switch
{
    "bind" or "status" => new JsonObject
    {
        ["account"] = JsonSerializer.SerializeToNode(binding, NativeJsonContext.Default.NativeAccountBinding),
        ["authenticated"] = true,
        ["capabilities"] = new JsonArray("listMessages", "getMessage", "listFolders", "listAttachments")
    },
    "listMessages" => new JsonObject
    {
        ["messages"] = new JsonArray(Enumerable.Range(request.Skip, request.Top)
            .Select(i => (JsonNode)Message($"native-v1.fixture-{i}")).ToArray()),
        ["hasMore"] = request.Skip == 0, ["nextOffset"] = request.Skip + request.Top, ["total"] = 100
    },
    "getMessage" => Message(request.ItemId!),
    "listFolders" => new JsonArray(new JsonObject { ["id"] = "native-v1.folder", ["displayName"] = "Inbox", ["totalItemCount"] = 100 }),
    "listAttachments" => new JsonArray(new JsonObject { ["id"] = "native-v1.attachment", ["name"] = "fixture.txt", ["size"] = 42 }),
    _ => null
};
using var document = JsonDocument.Parse(data?.ToJsonString() ?? "null");
var response = new NativeResponse(1, data is not null, data is null ? null : document.RootElement.Clone(),
    data is null ? new NativeError("NATIVE_UNSUPPORTED", "Synthetic unsupported operation.") : null);
Console.Write(JsonSerializer.Serialize(response, NativeJsonContext.Default.NativeResponse));
Environment.ExitCode = response.Ok ? 0 : 1;
