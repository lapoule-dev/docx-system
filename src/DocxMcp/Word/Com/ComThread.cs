using System.Collections.Concurrent;
using System.Runtime.Versioning;

namespace DocxMcp.Word.Com;

/// <summary>
/// Dedicated thread for every call into Word. Initialized as MTA: Word is an
/// out-of-process server, so calls are marshaled and this thread never needs a
/// message pump. One thread serializes all automation and keeps object lifetimes
/// on a single apartment.
/// </summary>
[SupportedOSPlatform("windows")]
public static class ComThread
{
    private static readonly BlockingCollection<Action> Queue = new();
    private static readonly Lazy<Thread> Worker = new(Start);
    [ThreadStatic] private static bool _onComThread;

    private static Thread Start()
    {
        var ready = new ManualResetEventSlim();
        Exception? initError = null;
        var thread = new Thread(() =>
        {
            var hr = OleNative.CoInitializeEx(0, OleNative.COINIT_MULTITHREADED);
            if (hr < 0 && hr != OleNative.RPC_E_CHANGED_MODE)
                initError = new ComCallException($"CoInitializeEx failed (0x{hr:X8}).", hr);
            _onComThread = true;
            ready.Set();
            if (initError is not null) return;
            foreach (var work in Queue.GetConsumingEnumerable())
                work();
        })
        {
            IsBackground = true,
            Name = "docx-mcp Word COM",
        };
        thread.Start();
        ready.Wait();
        if (initError is not null) throw initError;
        return thread;
    }

    /// <summary>Run <paramref name="func"/> on the COM thread and wait for its result.</summary>
    public static T Run<T>(Func<T> func)
    {
        if (_onComThread)
            return func();

        _ = Worker.Value;
        T result = default!;
        Exception? error = null;
        using var done = new ManualResetEventSlim();
        Queue.Add(() =>
        {
            try { result = func(); }
            catch (Exception ex) { error = ex; }
            finally { done.Set(); }
        });
        done.Wait();
        if (error is not null)
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(error).Throw();
        return result;
    }

    public static void Run(Action action) => Run(() => { action(); return true; });
}
