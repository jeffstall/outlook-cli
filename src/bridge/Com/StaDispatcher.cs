using System.Collections.Concurrent;
using System.Runtime.InteropServices;

namespace Microsoft.M365Tool.Bridge.Com;

/// <summary>
/// Dispatches work items to a dedicated STA (Single-Threaded Apartment) thread
/// with a Windows message pump.
///
/// WHY STA + MESSAGE PUMP:
///   Outlook COM objects require STA threading. But a bare STA thread is not enough —
///   COM cross-apartment calls (like Outlook showing a dialog or processing an event)
///   need the thread to pump Windows messages. Without a message pump, COM calls can
///   deadlock or return RPC_E_CALL_REJECTED.
///
///   The dispatcher combines:
///   1. A dedicated STA thread that runs a message loop
///   2. A bounded work queue for serializing requests
///   3. TaskCompletionSource for async/await bridging from HTTP handler threads
///
/// WHY BOUNDED QUEUE:
///   Outlook COM operations are serialized on one thread. Without backpressure,
///   many concurrent HTTP requests could fill unbounded memory. The bounded queue
///   lets callers get a 503/429 "busy" response instead of waiting forever.
///
/// WHY ONE THREAD (not a pool):
///   A single Outlook.Application COM object must be used from one STA thread.
///   Multiple STA threads with separate Application instances would open multiple
///   Outlook processes and cause conflicts. One thread = one Application = correct.
///
/// LIFECYCLE:
///   Created at startup, Dispose() joins the STA thread for clean shutdown.
///   If the STA thread crashes (e.g., unhandled COM exception), the bridge
///   should restart the whole process.
/// </summary>
public sealed partial class StaDispatcher : IDisposable
{
    /// <summary>
    /// Maximum queued work items before rejecting new requests.
    /// 50 is enough for reasonable concurrency while preventing memory issues.
    /// Each work item is a delegate + TaskCompletionSource — lightweight.
    /// </summary>
    private const int MaxQueueSize = 50;

    /// <summary>
    /// Maximum time to wait for a work item to complete before timing out.
    /// Outlook COM operations should complete within seconds. 30s covers
    /// slow operations like sending mail or large folder enumeration.
    /// </summary>
    private static readonly TimeSpan DefaultTimeout = TimeSpan.FromSeconds(30);

    private readonly BlockingCollection<WorkItem> _queue;
    private readonly Thread _staThread;
    private readonly CancellationTokenSource _cts = new();
    private bool _disposed;

    public StaDispatcher()
    {
        // WHY BoundedCapacity: prevents unbounded memory growth when Outlook is slow.
        // Callers get an exception (queue full) instead of waiting forever.
        _queue = new BlockingCollection<WorkItem>(MaxQueueSize);

        // WHY explicit STA thread (not Task.Run or ThreadPool):
        // ThreadPool threads are MTA by default. COM requires STA.
        // We set ApartmentState before starting — it can't be changed after.
        _staThread = new Thread(StaThreadLoop)
        {
            Name = "OutlookComStaThread",
            IsBackground = true // WHY: allows process exit even if thread is stuck
        };
        _staThread.SetApartmentState(ApartmentState.STA);
        _staThread.Start();
    }

    /// <summary>
    /// Run an action on the STA thread and return the result.
    ///
    /// WHY async Task (not blocking wait):
    ///   HTTP handlers are async. Blocking an HTTP thread to wait for the STA thread
    ///   would exhaust the thread pool under load. TaskCompletionSource lets the HTTP
    ///   handler await without blocking any threads.
    /// </summary>
    public async Task<T> RunAsync<T>(Func<T> action, TimeSpan? timeout = null)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);

        var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        var workItem = new WorkItem(() =>
        {
            try
            {
                var result = action();
                tcs.SetResult(result);
            }
            catch (Exception ex)
            {
                tcs.SetException(ex);
            }
        });

        // WHY TryAdd (not Add): returns false when queue is full or disposed.
        // This is the backpressure mechanism — callers get 503 "server busy".
        if (!_queue.TryAdd(workItem))
            throw new InvalidOperationException(
                "COM dispatcher queue is full. The bridge is overloaded — try again later.");

        // WHY timeout: prevents indefinite waits if the STA thread is stuck.
        var effectiveTimeout = timeout ?? DefaultTimeout;
        using var cts = CancellationTokenSource.CreateLinkedTokenSource(_cts.Token);
        cts.CancelAfter(effectiveTimeout);

        try
        {
            return await tcs.Task.WaitAsync(cts.Token);
        }
        catch (OperationCanceledException) when (_cts.IsCancellationRequested)
        {
            throw new ObjectDisposedException(nameof(StaDispatcher), "Bridge is shutting down.");
        }
        catch (OperationCanceledException)
        {
            throw new TimeoutException(
                $"COM operation timed out after {effectiveTimeout.TotalSeconds}s. " +
                "Outlook may be unresponsive or showing a dialog.");
        }
    }

    /// <summary>Run a void action on the STA thread.</summary>
    public async Task RunAsync(Action action, TimeSpan? timeout = null)
    {
        await RunAsync(() => { action(); return true; }, timeout);
    }

    /// <summary>
    /// The STA thread's main loop — processes work items while pumping Windows messages.
    ///
    /// WHY Application.DoEvents / MSG pump:
    ///   Without pumping messages, COM cross-apartment calls can deadlock. Outlook
    ///   needs to process its own internal messages (UI updates, event dispatching)
    ///   even when we're making automation calls. The message pump keeps COM healthy.
    ///
    /// WHY TryTake with timeout (not blocking Take):
    ///   We need to pump messages even when no work is queued. TryTake with a short
    ///   timeout (100ms) lets us alternate between processing work and pumping messages.
    /// </summary>
    private void StaThreadLoop()
    {
        try
        {
            while (!_cts.IsCancellationRequested)
            {
                // Process any pending work items
                if (_queue.TryTake(out var workItem, 100, _cts.Token))
                {
                    workItem.Execute();
                }

                // WHY pump messages even with no work: Outlook COM needs the STA thread
                // to pump messages for internal housekeeping (event delivery, UI updates).
                // Without this, Outlook can become unresponsive or reject future COM calls.
                PumpMessages();
            }
        }
        catch (OperationCanceledException)
        {
            // Normal shutdown — _cts was cancelled
        }
        catch (Exception ex)
        {
            // Unhandled exception on STA thread — log and let the process crash.
            // The bridge should be restarted by the caller (systemd, Windows service, etc.)
            Console.Error.WriteLine($"FATAL: STA thread crashed: {ex}");
        }
    }

    /// <summary>
    /// Pump Windows messages on the STA thread.
    ///
    /// WHY PeekMessage + DispatchMessage (not Application.DoEvents):
    ///   We're a console app, not a WinForms/WPF app. Application.DoEvents() requires
    ///   System.Windows.Forms which we don't want as a dependency. The Win32 message
    ///   pump achieves the same thing at a lower level.
    /// </summary>
    private static void PumpMessages()
    {
        while (PeekMessage(out var msg, IntPtr.Zero, 0, 0, PM_REMOVE))
        {
            TranslateMessage(ref msg);
            DispatchMessage(ref msg);
        }
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;

        _cts.Cancel();
        _queue.CompleteAdding();

        // WHY 5s join timeout: if the STA thread is stuck in a COM call, we don't
        // want to hang the process forever. After 5s, let the background thread die.
        _staThread.Join(TimeSpan.FromSeconds(5));

        _queue.Dispose();
        _cts.Dispose();
    }

    // ── Win32 message pump interop ──────────────────────────────────────

    private const uint PM_REMOVE = 0x0001;

    [StructLayout(LayoutKind.Sequential)]
    private struct MSG
    {
        public IntPtr hwnd;
        public uint message;
        public IntPtr wParam;
        public IntPtr lParam;
        public uint time;
        public POINT pt;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct POINT
    {
        public int x;
        public int y;
    }

    // WHY EntryPoint = "PeekMessageW": LibraryImport (unlike DllImport) does NOT
    // automatically append "W" for Unicode. The actual Win32 export is PeekMessageW,
    // not PeekMessage. Without this, you get EntryPointNotFoundException at runtime.
    // WHY LibraryImport (not DllImport): LibraryImport is source-generated, compatible
    // with NativeAOT trimming. DllImport uses runtime marshalling via Reflection.Emit
    // which fails under NativeAOT. Same Win32 calls, different codegen strategy.
    [LibraryImport("user32.dll", EntryPoint = "PeekMessageW")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool PeekMessage(out MSG lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax, uint wRemoveMsg);

    [LibraryImport("user32.dll", EntryPoint = "TranslateMessage")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool TranslateMessage(ref MSG lpMsg);

    [LibraryImport("user32.dll", EntryPoint = "DispatchMessageW")]
    private static partial IntPtr DispatchMessage(ref MSG lpMsg);

    /// <summary>Wrapper for a queued work item with its delegate.</summary>
    private sealed class WorkItem
    {
        private readonly Action _action;
        public WorkItem(Action action) => _action = action;
        public void Execute() => _action();
    }
}
