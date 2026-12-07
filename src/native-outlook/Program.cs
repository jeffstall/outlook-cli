using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.M365Tool.Native.Contracts;

namespace Microsoft.M365Tool.Native.Outlook;

internal static class Program
{
    [STAThread]
    private static async Task<int> Main(string[] args)
    {
        Console.OutputEncoding = new UTF8Encoding(false);
        if (args is ["--stdio-lines"]) return await RunSessionAsync();
        if (args is not ["--stdio"])
        {
            Console.Error.WriteLine("Optional Outlook native module. Invoke through outlook-cli account add-native, or send one protocol-v1 JSON request with --stdio.");
            return 1;
        }
        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(110));
        NativeResponse response;
        try
        {
            var input = await ReadInputAsync(deadline.Token);
            var request = JsonSerializer.Deserialize(input, NativeJsonContext.Default.NativeRequest)
                ?? throw new NativeException("NATIVE_REQUEST", "Supply a protocol-v1 JSON request.");
            NativePolicy.ValidateRequest(request);
            var session = await NativeSession.OpenAsync(request, deadline.Token);
            JsonNode data;
            if (request.Operation is "bind" or "status")
            {
                data = new JsonObject
                {
                    ["account"] = JsonSerializer.SerializeToNode(session.Binding, NativeJsonContext.Default.NativeAccountBinding),
                    ["provider"] = "native-outlook",
                    ["policy"] = "exchange-delegated-read-v1",
                    ["capabilities"] = Capabilities(),
                    ["authenticated"] = true,
                    ["supportsStdioLines"] = true
                };
            }
            else
            {
                using var http = new HttpClient(new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false })
                    { Timeout = TimeSpan.FromSeconds(30) };
                data = await new NativeReader(http, session).ExecuteAsync(request, deadline.Token);
            }
            using var document = JsonDocument.Parse(data.ToJsonString());
            response = new(NativeProtocol.Version, true, document.RootElement.Clone(), null);
        }
        catch (Exception ex)
        {
            var error = ex switch
            {
                NativeException native => new NativeError(native.Code, native.Message),
                OperationCanceledException => new NativeError("NATIVE_TIMEOUT", "The native read timed out. Check Windows sign-in and connectivity before retrying."),
                HttpRequestException => new NativeError("NATIVE_NETWORK", "Exchange could not be reached. Check the network and retry this read."),
                JsonException or FormatException => new NativeError("NATIVE_FORMAT", "Invalid request or unexpected service data. Check the module version and account configuration."),
                _ => new NativeError("NATIVE_FAILURE", "Native Outlook access failed. Check the installed module, Windows work-account sign-in and supported capabilities.")
            };
            response = new(NativeProtocol.Version, false, null, error);
        }
        var output = JsonSerializer.SerializeToUtf8Bytes(response, NativeJsonContext.Default.NativeResponse);
        if (output.Length > NativeProtocol.MaxResponseBytes)
        {
            response = new(NativeProtocol.Version, false, null,
                new NativeError("NATIVE_RESPONSE_LIMIT", "The response exceeded the native module limit. Request fewer messages."));
            output = JsonSerializer.SerializeToUtf8Bytes(response, NativeJsonContext.Default.NativeResponse);
        }
        await Console.OpenStandardOutput().WriteAsync(output);
        return response.Ok ? 0 : 1;
    }

    private static async Task<int> RunSessionAsync()
    {
        using var lifetime = new CancellationTokenSource(TimeSpan.FromMinutes(10));
        using var input = Console.OpenStandardInput();
        using var output = Console.OpenStandardOutput();
        using var http = new HttpClient(new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false })
            { Timeout = TimeSpan.FromSeconds(30) };
        NativeSession? session = null;
        NativeAccountBinding? binding = null;
        for (var count = 0; count < 256; count++)
        {
            NativeResponse response;
            try
            {
                using var deadline = CancellationTokenSource.CreateLinkedTokenSource(lifetime.Token);
                deadline.CancelAfter(TimeSpan.FromSeconds(110));
                var frame = await NativeJsonFrames.ReadAsync(input, NativeProtocol.MaxRequestBytes, deadline.Token);
                if (frame is null) return 0;
                var request = JsonSerializer.Deserialize(frame, NativeJsonContext.Default.NativeRequest)
                    ?? throw new NativeException("NATIVE_REQUEST", "Supply one protocol-v1 request per line.");
                NativePolicy.ValidateRequest(request);
                if (request.Operation == "bind")
                    throw new NativeException("NATIVE_SELECTION", "Register accounts with the one-request --stdio mode.");
                if (binding is not null && request.Account != binding)
                    throw new NativeException("NATIVE_ACCOUNT_MISMATCH", "A read session cannot switch its saved account binding.");
                binding ??= request.Account;
                session ??= await NativeSession.OpenAsync(request, deadline.Token);

                // Each operation retains its original network budget while sharing only the bound host.
                var data = request.Operation == "status"
                    ? new JsonObject
                    {
                        ["account"] = JsonSerializer.SerializeToNode(session.Binding, NativeJsonContext.Default.NativeAccountBinding),
                        ["authenticated"] = true, ["supportsStdioLines"] = true,
                        ["provider"] = "native-outlook", ["policy"] = "exchange-delegated-read-v1",
                        ["capabilities"] = Capabilities()
                    }
                    : await new NativeReader(http, session).ExecuteAsync(request, deadline.Token);
                using var document = JsonDocument.Parse(data.ToJsonString());
                response = new(NativeProtocol.Version, true, document.RootElement.Clone(), null);
            }
            catch (Exception ex)
            {
                var error = ex is NativeException native ? new NativeError(native.Code, native.Message)
                    : new NativeError("NATIVE_SESSION", "The bounded native session failed. Check its module version, Windows sign-in and network.");
                response = new(NativeProtocol.Version, false, null, error);
            }
            var bytes = JsonSerializer.SerializeToUtf8Bytes(response, NativeJsonContext.Default.NativeResponse);
            if (bytes.Length > NativeProtocol.MaxResponseBytes)
                bytes = JsonSerializer.SerializeToUtf8Bytes(new NativeResponse(NativeProtocol.Version, false, null,
                    new("NATIVE_RESPONSE_LIMIT", "Request fewer messages.")), NativeJsonContext.Default.NativeResponse);
            await output.WriteAsync(bytes);
            await output.WriteAsync(new byte[] { 10 });
            await output.FlushAsync();
            if (!response.Ok) return 1;
        }
        return 0;
    }

    private static async Task<byte[]> ReadInputAsync(CancellationToken ct)
    {
        using var input = Console.OpenStandardInput();
        using var memory = new MemoryStream();
        var buffer = new byte[4096];
        int count;
        while ((count = await input.ReadAsync(buffer, ct)) > 0)
        {
            if (memory.Length + count > NativeProtocol.MaxRequestBytes)
                throw new NativeException("NATIVE_REQUEST_LIMIT", "Reduce the request size to at most 64 KiB.");
            memory.Write(buffer, 0, count);
        }
        return memory.ToArray();
    }

    private static JsonArray Capabilities() =>
        new("listFolders", "listMessages", "getMessage", "getConversation", "listAttachments", "listCalendarEvents");
}
