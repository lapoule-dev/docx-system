using System.Runtime.Versioning;
using DocxMcp.ExternalChanges;
using DocxMcp.Grpc;
using DocxMcp.Word.Com;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;

namespace DocxMcp.Word.Live;

/// <summary>Wires the Word live mirror into the local MCP server and the CLI.</summary>
public static class WordLiveSetup
{
    /// <summary>
    /// True on Windows unless DOCX_WORD_LIVE=false. The COM layer only starts talking
    /// to Word when a session is actually mirrored (word_open).
    /// </summary>
    public static bool IsAvailable =>
        OperatingSystem.IsWindows()
        && !string.Equals(Environment.GetEnvironmentVariable("DOCX_WORD_LIVE"), "false", StringComparison.OrdinalIgnoreCase);

    [SupportedOSPlatform("windows")]
    public static WordLiveMirror CreateMirror(ILoggerFactory? loggerFactory = null)
    {
        var storageRoot = StorageClientOptions.FromEnvironment().GetEffectiveLocalStorageDir();
        return new WordLiveMirror(
            new ComWordAutomation(),
            new MirrorStateStore(storageRoot),
            loggerFactory?.CreateLogger<WordLiveMirror>());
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
