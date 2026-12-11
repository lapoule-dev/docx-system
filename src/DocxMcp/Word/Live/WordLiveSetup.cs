using DocxMcp.ExternalChanges;
using DocxMcp.Grpc;
using DocxMcp.Word.Com;
using DocxMcp.Word.OfficeJs;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;

namespace DocxMcp.Word.Live;

/// <summary>Wires the Word live mirror into the local MCP server and the CLI.</summary>
public static class WordLiveSetup
{
    /// <summary>
    /// How docx-mcp drives Word: <c>com</c> (Windows, Word desktop, no add-in) or
    /// <c>officejs</c> (the docx-mcp add-in + local docx-word-bridge: Windows, Mac,
    /// Word on the web). DOCX_WORD_BACKEND; default com on Windows, officejs elsewhere.
    /// </summary>
    public static string Backend
    {
        get
        {
            var value = Environment.GetEnvironmentVariable("DOCX_WORD_BACKEND")?.Trim().ToLowerInvariant();
            return value is "com" or "officejs" ? value : OperatingSystem.IsWindows() ? "com" : "officejs";
        }
    }

    /// <summary>
    /// True unless DOCX_WORD_LIVE=false, on Windows and macOS, or anywhere with
    /// DOCX_WORD_BACKEND=officejs. Nothing talks to Word until a session is actually
    /// mirrored (word_open).
    /// </summary>
    public static bool IsAvailable =>
        !string.Equals(Environment.GetEnvironmentVariable("DOCX_WORD_LIVE"), "false", StringComparison.OrdinalIgnoreCase)
        && (OperatingSystem.IsWindows() || OperatingSystem.IsMacOS()
            || string.Equals(Environment.GetEnvironmentVariable("DOCX_WORD_BACKEND")?.Trim(), "officejs", StringComparison.OrdinalIgnoreCase));

    public static WordLiveMirror CreateMirror(ILoggerFactory? loggerFactory = null)
    {
        var storageRoot = StorageClientOptions.FromEnvironment().GetEffectiveLocalStorageDir();
        return new WordLiveMirror(
            CreateAutomation(),
            new MirrorStateStore(storageRoot),
            loggerFactory?.CreateLogger<WordLiveMirror>());
    }

    private static IWordAutomation CreateAutomation()
    {
        if (Backend == "com" && OperatingSystem.IsWindows())
            return new ComWordAutomation();
        return new OfficeJsWordAutomation(new BridgeClient(BridgeSettings.FromEnvironment()));
    }

    /// <summary>
    /// Flag Word-side edits of every mirrored session as pending external changes,
    /// so the next edit is blocked until they are reviewed or synced (same flow as a
    /// file modified on disk).
    /// </summary>
    public static int DetectWordEdits(string tenantId, SessionManager sessions, SyncManager sync,
        ExternalChangeGate gate, ILogger? logger = null)
    {
        var mirror = sync.LiveMirror;
        if (mirror is null)
            return 0;

        var flagged = 0;
        foreach (var (id, _) in sessions.List())
        {
            try
            {
                if (!sync.IsWordLive(tenantId, id) || gate.HasPendingChanges(tenantId, id))
                    continue;
                if (!mirror.HasWordChanged(tenantId, id))
                    continue;
                gate.NotifyExternalChange(tenantId, sessions, id, sync);
                flagged++;
            }
            catch (Exception ex)
            {
                logger?.LogDebug(ex, "Word edit detection failed for session {SessionId}.", id);
            }
        }
        return flagged;
    }
}

/// <summary>
/// Background check (local stdio server) for edits made directly in Word.
/// </summary>
public sealed class WordLivePoller : BackgroundService
{
    private static readonly TimeSpan Interval = TimeSpan.FromSeconds(2);
    private readonly SessionManager _sessions;
    private readonly SyncManager _sync;
    private readonly ExternalChangeGate _gate;
    private readonly ILogger<WordLivePoller> _logger;

    public WordLivePoller(SessionManager sessions, SyncManager sync, ExternalChangeGate gate,
        ILogger<WordLivePoller>? logger = null)
    {
        _sessions = sessions;
        _sync = sync;
        _gate = gate;
        _logger = logger ?? NullLogger<WordLivePoller>.Instance;
    }

    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        while (!stoppingToken.IsCancellationRequested)
        {
            try
            {
                await Task.Delay(Interval, stoppingToken);
            }
            catch (OperationCanceledException)
            {
                return;
            }

            try
            {
                var flagged = WordLiveSetup.DetectWordEdits(_sessions.TenantId, _sessions, _sync, _gate, _logger);
                if (flagged > 0)
                    _logger.LogInformation("Detected edits made in Word for {Count} session(s).", flagged);
            }
            catch (Exception ex)
            {
                _logger.LogDebug(ex, "Word live poll failed.");
            }
        }
    }
}
