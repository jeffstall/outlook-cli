using System.Diagnostics;
using System.Text.Json;

namespace Microsoft.M365Tool.Native.Contracts;

public static class NativeModuleClient
{
    public static void ValidateModule(string? modulePath)
    {
        if (!OperatingSystem.IsWindows())
            throw new InvalidOperationException("NATIVE_PLATFORM: Native Outlook requires a signed-in Windows user session.");
        if (string.IsNullOrWhiteSpace(modulePath) || !Path.IsPathFullyQualified(modulePath) ||
            !(modulePath.EndsWith(".dll", StringComparison.OrdinalIgnoreCase) ||
              modulePath.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException("NATIVE_MODULE_PATH: Configure an absolute path to the optional outlook-native.dll or .exe.");
        if (!File.Exists(modulePath))
            throw new InvalidOperationException("NATIVE_MODULE_MISSING: Publish the optional native-outlook module and register its installed path with account add-native.");
    }

    public static async Task<JsonElement> InvokeAsync(string modulePath, NativeRequest request,
        CancellationToken cancellationToken = default)
    {
        ValidateModule(modulePath);
        var input = JsonSerializer.SerializeToUtf8Bytes(request, NativeJsonContext.Default.NativeRequest);
        if (input.Length > NativeProtocol.MaxRequestBytes)
            throw new InvalidOperationException("NATIVE_REQUEST_LIMIT: Reduce the request size and try again.");
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeout.CancelAfter(TimeSpan.FromSeconds(NativeProtocol.TimeoutSeconds));
        var start = new ProcessStartInfo
        {
            FileName = modulePath.EndsWith(".dll", StringComparison.OrdinalIgnoreCase) ? "dotnet" : modulePath,
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true
        };
        if (modulePath.EndsWith(".dll", StringComparison.OrdinalIgnoreCase))
            start.ArgumentList.Add(modulePath);
        start.ArgumentList.Add("--stdio");
        using var process = new Process { StartInfo = start };
        try
        {
            if (!process.Start())
                throw new InvalidOperationException("NATIVE_MODULE_START: Could not start the optional module. Check its installation.");
        }
        catch (System.ComponentModel.Win32Exception)
        {
            throw new InvalidOperationException("NATIVE_MODULE_START: Install the module and .NET 10 runtime, or use its self-contained executable.");
        }

        // Drain both streams concurrently; neither module diagnostics nor mailbox data belongs in errors.
        var outputTask = ReadBoundedAsync(process.StandardOutput.BaseStream, timeout);
        var errorTask = ReadBoundedAsync(process.StandardError.BaseStream, timeout);
        try
        {
            await process.StandardInput.BaseStream.WriteAsync(input, timeout.Token);
            process.StandardInput.Close();
            await process.WaitForExitAsync(timeout.Token);
            var output = await outputTask;
            await errorTask;
            NativeResponse? response;
            try
            {
                response = JsonSerializer.Deserialize(output, NativeJsonContext.Default.NativeResponse);
            }
            catch (JsonException)
            {
                throw new InvalidOperationException("NATIVE_MODULE_PROTOCOL: Invalid module response. Install a matching native module version.");
            }
            if (response is null || response.Protocol != NativeProtocol.Version)
                throw new InvalidOperationException("NATIVE_MODULE_PROTOCOL: Unsupported module protocol. Install a matching native module version.");
            if (!response.Ok)
                throw new InvalidOperationException($"{response.Error?.Code ?? "NATIVE_MODULE_ERROR"}: {response.Error?.Message ?? "The module could not complete the request."}");
            if (process.ExitCode != 0 || !response.Data.HasValue)
                throw new InvalidOperationException("NATIVE_MODULE_FAILED: The module did not finish successfully. Check its installation and Windows sign-in.");
            return response.Data.Value;
        }
        catch (OperationCanceledException) when (outputTask.IsFaulted || errorTask.IsFaulted)
        {
            if (outputTask.IsFaulted) await outputTask;
            await errorTask;
            throw;
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            throw new InvalidOperationException("NATIVE_TIMEOUT: The native request timed out. Check Windows sign-in and connectivity before retrying this read.");
        }
        catch (IOException)
        {
            throw new InvalidOperationException("NATIVE_MODULE_IO: Communication with the optional module failed. Check its installation and protocol version.");
        }
        finally
        {
            if (!process.HasExited)
                process.Kill(entireProcessTree: true);
            await process.WaitForExitAsync();
            try { await Task.WhenAll(outputTask, errorTask); }
            catch (Exception ex) when (ex is IOException or OperationCanceledException or InvalidOperationException) { }
        }
    }

    private static async Task<byte[]> ReadBoundedAsync(Stream stream, CancellationTokenSource stop)
    {
        try
        {
            using var result = new MemoryStream();
            var buffer = new byte[8192];
            int count;
            while ((count = await stream.ReadAsync(buffer, stop.Token)) > 0)
            {
                if (result.Length + count > NativeProtocol.MaxResponseBytes)
                    throw new InvalidOperationException("NATIVE_RESPONSE_LIMIT: The module response exceeded its limit. Request fewer messages.");
                result.Write(buffer, 0, count);
            }
            return result.ToArray();
        }
        catch
        {
            stop.Cancel();
            throw;
        }
    }
}
