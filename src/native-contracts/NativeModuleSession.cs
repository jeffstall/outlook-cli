using System.Diagnostics;
using System.Text.Json;

namespace Microsoft.M365Tool.Native.Contracts;

/// <summary>A sequential, account-bound optional-module session; tokens remain inside the module.</summary>
public sealed class NativeModuleSession : IAsyncDisposable
{
    private readonly Process process;
    private readonly SemaphoreSlim gate = new(1, 1);
    private readonly CancellationTokenSource lifetime = new(TimeSpan.FromMinutes(10));
    private readonly Task stderr;
    private bool disposed;

    public NativeModuleSession(string modulePath)
    {
        NativeModuleClient.ValidateModule(modulePath);
        var start = new ProcessStartInfo
        {
            FileName = modulePath.EndsWith(".dll", StringComparison.OrdinalIgnoreCase) ? "dotnet" : modulePath,
            UseShellExecute = false, CreateNoWindow = true,
            RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true
        };
        if (modulePath.EndsWith(".dll", StringComparison.OrdinalIgnoreCase)) start.ArgumentList.Add(modulePath);
        start.ArgumentList.Add("--stdio-lines");
        process = new Process { StartInfo = start };
        try
        {
            if (!process.Start()) throw new InvalidOperationException("NATIVE_MODULE_START: Check the optional module installation.");
        }
        catch (System.ComponentModel.Win32Exception)
        {
            process.Dispose();
            throw new InvalidOperationException("NATIVE_MODULE_START: Install the matching module and .NET runtime.");
        }
        stderr = DrainErrorsAsync();
    }

    public async Task<JsonElement> InvokeAsync(NativeRequest request, CancellationToken ct = default)
    {
        await gate.WaitAsync(ct);
        Task<JsonElement> exchange;
        try
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            exchange = ExchangeAsync(request);
        }
        catch
        {
            gate.Release();
            throw;
        }

        // WHY: caller cancellation (a user clicking past an item) only stops waiting. Killing the
        // process here discarded its warm Exchange sign-in on every abandoned read; instead the frame
        // completes in the background, its late response is discarded, and the gate then reopens.
        _ = exchange.ContinueWith(static task => _ = task.Exception, CancellationToken.None,
            TaskContinuationOptions.OnlyOnFaulted | TaskContinuationOptions.ExecuteSynchronously, TaskScheduler.Default);
        return await exchange.WaitAsync(ct);
    }

    private async Task<JsonElement> ExchangeAsync(NativeRequest request)
    {
        var frameStarted = false;
        try
        {
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(lifetime.Token);
            timeout.CancelAfter(TimeSpan.FromSeconds(NativeProtocol.TimeoutSeconds));
            var input = JsonSerializer.SerializeToUtf8Bytes(request, NativeJsonContext.Default.NativeRequest);
            if (input.Length > NativeProtocol.MaxRequestBytes)
                throw new InvalidOperationException("NATIVE_REQUEST_LIMIT: Reduce the request size.");
            frameStarted = true;
            await process.StandardInput.BaseStream.WriteAsync(input, timeout.Token);
            await process.StandardInput.BaseStream.WriteAsync(new byte[] { 10 }, timeout.Token);
            await process.StandardInput.BaseStream.FlushAsync(timeout.Token);
            var output = await NativeJsonFrames.ReadAsync(process.StandardOutput.BaseStream,
                NativeProtocol.MaxResponseBytes, timeout.Token);
            NativeResponse? response;
            try
            {
                response = output is null ? null :
                    JsonSerializer.Deserialize(output, NativeJsonContext.Default.NativeResponse);
            }
            catch (JsonException)
            {
                throw new InvalidOperationException("NATIVE_MODULE_PROTOCOL: Install a matching native module.");
            }
            if (response is null || response.Protocol != NativeProtocol.Version)
                throw new InvalidOperationException("NATIVE_MODULE_PROTOCOL: The session ended or returned an invalid response.");

            // WHY: a complete, well-formed error frame (sign-in required, item not found) leaves the
            // stream aligned, so the process stays reusable; only broken frames reach the kill below.
            frameStarted = false;
            if (!response.Ok || !response.Data.HasValue)
                throw new InvalidOperationException($"{response.Error?.Code ?? "NATIVE_MODULE_ERROR"}: {response.Error?.Message ?? "The bounded read failed."}");
            return response.Data.Value;
        }
        catch when (frameStarted)
        {
            // WHY: a protocol, I/O or timeout failure mid-frame cannot be safely reused; do not mix
            // the next request with an old response.
            lifetime.Cancel();
            if (!process.HasExited) process.Kill(entireProcessTree: true);
            throw;
        }
        finally { gate.Release(); }
    }

    private async Task DrainErrorsAsync()
    {
        var bytes = new byte[4096];
        var total = 0;
        try
        {
            int count;
            while ((count = await process.StandardError.BaseStream.ReadAsync(bytes, lifetime.Token)) > 0)
            {
                total += count;
                if (total > NativeProtocol.MaxResponseBytes)
                {
                    lifetime.Cancel();
                    if (!process.HasExited) process.Kill(entireProcessTree: true);
                    break;
                }
            }
        }
        catch (Exception ex) when (ex is IOException or OperationCanceledException) { }
    }

    public async ValueTask DisposeAsync()
    {
        // WHY: an abandoned in-flight frame must not delay shutdown by its full request timeout;
        // cancelling the lifetime aborts and reaps it before the gate is taken.
        try { lifetime.Cancel(); }
        catch (ObjectDisposedException) { }
        await gate.WaitAsync();
        try
        {
            if (disposed) return;
            disposed = true;
            process.StandardInput.Close();
            lifetime.Cancel();
            if (!process.HasExited) process.Kill(entireProcessTree: true);
            await process.WaitForExitAsync();
            await stderr;
            process.Dispose();
            lifetime.Dispose();
        }
        finally { gate.Release(); }
    }
}

public static class NativeJsonFrames
{
    public static async Task<byte[]?> ReadAsync(Stream stream, int maximumBytes, CancellationToken ct)
    {
        using var bytes = new MemoryStream();
        var buffer = new byte[4096];
        int count;
        while ((count = await stream.ReadAsync(buffer, ct)) > 0)
        {
            var newline = Array.IndexOf(buffer, (byte)10, 0, count);
            var length = newline < 0 ? count : newline;
            if (bytes.Length + length > maximumBytes)
                throw new InvalidOperationException("NATIVE_FRAME_LIMIT: Reduce the bounded request or response size.");
            bytes.Write(buffer, 0, length);
            if (newline >= 0)
            {
                // The protocol is request/response, not pipelined: trailing frames are never accepted.
                if (newline != count - 1)
                    throw new InvalidOperationException("NATIVE_MODULE_PROTOCOL: Send one JSON frame at a time.");
                return bytes.ToArray();
            }
        }
        if (bytes.Length > 0)
            throw new InvalidOperationException("NATIVE_MODULE_PROTOCOL: The JSON frame ended before its delimiter.");
        return null;
    }
}
