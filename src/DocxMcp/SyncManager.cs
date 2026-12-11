using DocxMcp.Grpc;
using DocxMcp.Word;
using DocxMcp.Word.Live;
using Microsoft.Extensions.Logging;

namespace DocxMcp;

/// <summary>
/// Manages file synchronization and external watch lifecycle.
/// Independent from SessionManager — receives bytes from callers, not sessions.
/// </summary>
public sealed class SyncManager
{
    private readonly ISyncStorage _sync;
    private readonly ILogger<SyncManager> _logger;
    private readonly bool _autoSaveEnabled;

    /// <summary>
    /// True when sync goes through a remote backend (GDrive, etc.) — local is not available.
    /// </summary>
    public bool IsRemoteSync { get; }

    /// <summary>
    /// Live mirror into Microsoft Word (Windows only; null elsewhere). Sessions whose
    /// source is <see cref="SourceType.WordLive"/> are pushed into Word after every
    /// WAL entry instead of being written to their file.
    /// </summary>
    public WordLiveMirror? LiveMirror { get; set; }

    /// <summary>Outcome of the last push into Word, per session (for tool results).</summary>
    public PushResult? LastWordPush { get; private set; }

    public SyncManager(ISyncStorage sync, ILogger<SyncManager> logger)
    {
        _sync = sync;
        _logger = logger;

        var autoSaveEnv = Environment.GetEnvironmentVariable("DOCX_AUTO_SAVE");
        _autoSaveEnabled = autoSaveEnv is null || !string.Equals(autoSaveEnv, "false", StringComparison.OrdinalIgnoreCase);

        IsRemoteSync = !string.IsNullOrEmpty(Environment.GetEnvironmentVariable("SYNC_GRPC_URL"));
    }

    /// <summary>
    /// Set or update the source for a session with typed source descriptor.
    /// Registers or updates the source, then starts watching for external changes.
    /// </summary>
    public void SetSource(string tenantId, string sessionId,
        SourceType sourceType, string? connectionId, string path, string? fileId, bool autoSync)
    {
        var resolvedPath = sourceType == SourceType.LocalFile ? System.IO.Path.GetFullPath(path) : path;

        try
        {
            // Check if source is already registered
            var status = _sync.GetSyncStatusAsync(tenantId, sessionId).GetAwaiter().GetResult();

            if (status is not null)
            {
                // Update existing source
                var (success, error) = _sync.UpdateSourceAsync(
                    tenantId, sessionId,
                    sourceType, connectionId, resolvedPath, fileId, autoSync
                ).GetAwaiter().GetResult();

                if (!success)
                    throw new InvalidOperationException($"Failed to update source: {error}");

                _logger.LogInformation("Updated source for session {SessionId}: {Path} (auto_sync={AutoSync})",
                    sessionId, resolvedPath, autoSync);
            }
            else
            {
                // Register new source
                var (success, error) = _sync.RegisterSourceAsync(
                    tenantId, sessionId,
                    sourceType, connectionId, resolvedPath, fileId, autoSync
                ).GetAwaiter().GetResult();

                if (!success)
                    throw new InvalidOperationException($"Failed to register source: {error}");

                _logger.LogInformation("Registered source for session {SessionId}: {Path} (auto_sync={AutoSync})",
                    sessionId, resolvedPath, autoSync);
            }

            // Start watching for external changes
            try
            {
                var (watchSuccess, watchId, watchError) = _sync.StartWatchAsync(
                    tenantId, sessionId,
                    sourceType, connectionId, resolvedPath, fileId
                ).GetAwaiter().GetResult();

                if (watchSuccess)
                    _logger.LogDebug("Started external watch for session {SessionId}: watchId={WatchId}", sessionId, watchId);
                else
                    _logger.LogWarning("Failed to start external watch for session {SessionId}: {Error}", sessionId, watchError);
            }
            catch (Exception watchEx)
            {
                _logger.LogWarning(watchEx, "Exception starting external watch for session {SessionId}", sessionId);
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to set source for session {SessionId}.", sessionId);
            throw;
        }
    }

    /// <summary>
    /// Set or update the source path for a session (local files only, backward compat).
    /// Throws in cloud mode — use the full overload with explicit source type.
    /// </summary>
    public void SetSource(string tenantId, string sessionId, string path, bool autoSync)
    {
        if (IsRemoteSync)
            throw new InvalidOperationException(
                "Cannot set local source in cloud mode. Use SetSource with explicit source type.");
        SetSource(tenantId, sessionId, SourceType.LocalFile, null, path, null, autoSync);
    }

    /// <summary>
    /// Register a source and start watching. Used during Open and RestoreSessions.
    /// </summary>
    public void RegisterAndWatch(string tenantId, string sessionId, string path, bool autoSync)
    {
        var absolutePath = System.IO.Path.GetFullPath(path);

        try
        {
            var (success, error) = _sync.RegisterSourceAsync(
                tenantId, sessionId,
                SourceType.LocalFile, null, absolutePath, null, autoSync
            ).GetAwaiter().GetResult();

            if (!success)
            {
                _logger.LogWarning("Failed to register source for session {SessionId}: {Error}", sessionId, error);
            }
            else
            {
                _logger.LogDebug("Registered source for session {SessionId}: {Path}", sessionId, absolutePath);
            }

            // Start watching
            try
            {
                var (watchSuccess, watchId, watchError) = _sync.StartWatchAsync(
                    tenantId, sessionId,
                    SourceType.LocalFile, null, absolutePath, null
                ).GetAwaiter().GetResult();

                if (watchSuccess)
                    _logger.LogDebug("Started external watch for session {SessionId}: watchId={WatchId}", sessionId, watchId);
                else
                    _logger.LogWarning("Failed to start external watch for session {SessionId}: {Error}", sessionId, watchError);
            }
            catch (Exception watchEx)
            {
                _logger.LogWarning(watchEx, "Exception starting external watch for session {SessionId}", sessionId);
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to register and watch for session {SessionId}.", sessionId);
        }
    }

    /// <summary>
    /// Get the sync status for a session.
    /// </summary>
    public SyncStatusDto? GetSyncStatus(string tenantId, string sessionId)
    {
        return _sync.GetSyncStatusAsync(tenantId, sessionId).GetAwaiter().GetResult();
    }

    /// <summary>
    /// Save session data to its registered source.
    /// </summary>
    public void Save(string tenantId, string sessionId, byte[] data)
    {
        if (IsWordLive(tenantId, sessionId))
        {
            // Word holds the file open: save through Word, after making sure it shows `data`.
            PushToWord(tenantId, sessionId, data);
            LiveMirror!.SaveInWord(tenantId, sessionId);
            return;
        }

        var status = _sync.GetSyncStatusAsync(tenantId, sessionId).GetAwaiter().GetResult();
        if (status is null)
        {
            throw new InvalidOperationException(
                $"No save target registered for session '{sessionId}'. Use document_set_source to set a path first.");
        }

        var (success, error, _) = _sync.SyncToSourceAsync(tenantId, sessionId, data).GetAwaiter().GetResult();

        if (!success)
        {
            throw new InvalidOperationException($"Failed to save session '{sessionId}': {error}");
        }

        _logger.LogDebug("Saved session {SessionId} to {Path}.", sessionId, status.Path);
    }

    /// <summary>
    /// Auto-save if enabled and source is registered with auto-sync.
    /// Returns true if auto-save was performed.
    /// </summary>
    public bool MaybeAutoSave(string tenantId, string sessionId, byte[] data)
    {
        // Word live mirror: always push, whatever DOCX_AUTO_SAVE says (it is a view,
        // not a file write). Word holds the file; saving it stays the user's call.
        if (IsWordLive(tenantId, sessionId))
            return PushToWord(tenantId, sessionId, data);

        if (!_autoSaveEnabled)
            return false;

        try
        {
            var status = _sync.GetSyncStatusAsync(tenantId, sessionId).GetAwaiter().GetResult();
            if (status is null || !status.AutoSyncEnabled)
                return false;

            var (success, error, syncedAt) = _sync.SyncToSourceAsync(tenantId, sessionId, data).GetAwaiter().GetResult();

            if (!success)
            {
                _logger.LogWarning("Auto-save failed for session {SessionId}: {Error}", sessionId, error);
                return false;
            }

            _logger.LogDebug("Auto-saved session {SessionId} to {Path} (synced_at={SyncedAt}).",
                sessionId, status.Path, syncedAt);
            return true;
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Auto-save failed for session {SessionId}.", sessionId);
            return false;
        }
    }

    /// <summary>
    /// Stop watching a session's source file.
    /// </summary>
    public void StopWatch(string tenantId, string sessionId)
    {
        try
        {
            _sync.StopWatchAsync(tenantId, sessionId).GetAwaiter().GetResult();
            _logger.LogDebug("Stopped external watch for session {SessionId}", sessionId);
        }
        catch (Exception ex)
        {
            _logger.LogDebug(ex, "Failed to stop external watch for session {SessionId} (may not have been watching)", sessionId);
        }
    }

    // =========================================================================
    // Browse Operations (delegation to ISyncStorage)
    // =========================================================================

    /// <summary>
    /// List available storage connections for the tenant.
    /// </summary>
    public List<ConnectionInfoDto> ListConnections(string tenantId, SourceType? filterType = null)
    {
        return _sync.ListConnectionsAsync(tenantId, filterType).GetAwaiter().GetResult();
    }

    /// <summary>
    /// List files in a connection folder.
    /// </summary>
    public FileListResultDto ListFiles(string tenantId, SourceType sourceType, string? connectionId,
        string? path = null, string? pageToken = null, int pageSize = 50)
    {
        return _sync.ListConnectionFilesAsync(tenantId, sourceType, connectionId, path, pageToken, pageSize).GetAwaiter().GetResult();
    }

    /// <summary>
    /// Download a file from a connection.
    /// </summary>
    public byte[] DownloadFile(string tenantId, SourceType sourceType, string? connectionId,
        string path, string? fileId = null)
    {
        return _sync.DownloadFromSourceAsync(tenantId, sourceType, connectionId, path, fileId).GetAwaiter().GetResult();
    }

    /// <summary>
    /// Read the current source file bytes — downloads from cloud or reads from local disk.
    /// Returns null if no source is available.
    /// </summary>
    public byte[]? ReadSourceBytes(string tenantId, string sessionId, string? localSourcePath)
    {
        var status = GetSyncStatus(tenantId, sessionId);
        if (status?.SourceType == SourceType.WordLive)
            return LiveMirror?.ReadWordBytes(tenantId, sessionId);
        if (status != null && status.SourceType != SourceType.LocalFile)
            return DownloadFile(tenantId, status.SourceType,
                status.ConnectionId, status.Path, status.FileId);

        if (localSourcePath != null && File.Exists(localSourcePath))
            return File.ReadAllBytes(localSourcePath);

        return null;
    }

    // =========================================================================
    // Word live mirror
    // =========================================================================

    /// <summary>True when the session is mirrored into Word on this machine.</summary>
    public bool IsWordLive(string tenantId, string sessionId)
    {
        if (LiveMirror is null)
            return false;
        try
        {
            return GetSyncStatus(tenantId, sessionId)?.SourceType == SourceType.WordLive;
        }
        catch (Exception ex)
        {
            _logger.LogDebug(ex, "Could not read sync status for session {SessionId}.", sessionId);
            return false;
        }
    }

    private bool PushToWord(string tenantId, string sessionId, byte[] data)
    {
        try
        {
            var result = LiveMirror!.Push(tenantId, sessionId, data);
            LastWordPush = result;
            if (result.Status != PushStatus.Pushed)
                return false;

            // Record the sync in the storage server (no file write for WordLive sources).
            var (success, error, _) = _sync.SyncToSourceAsync(tenantId, sessionId, data).GetAwaiter().GetResult();
            if (!success)
                _logger.LogDebug("Recording Word live sync failed for {SessionId}: {Error}", sessionId, error);
            return true;
        }
        catch (Exception ex)
        {
            LastWordPush = new PushResult(PushStatus.NotOpen, Message: ex.Message);
            _logger.LogWarning(ex, "Push into Word failed for session {SessionId}.", sessionId);
            return false;
        }
    }

    /// <summary>
    /// Bind the session to <paramref name="path"/> in Word: the storage server records a
    /// WordLive source (persisted in the session index, so every process sees it) and the
    /// file watcher stops, since Word now owns the file.
    /// </summary>
    public void BindWordLive(string tenantId, string sessionId, string path)
    {
        StopWatch(tenantId, sessionId);
        var status = _sync.GetSyncStatusAsync(tenantId, sessionId).GetAwaiter().GetResult();
        var (success, error) = status is null
            ? _sync.RegisterSourceAsync(tenantId, sessionId, SourceType.WordLive, null, path, null, true)
                .GetAwaiter().GetResult()
            : _sync.UpdateSourceAsync(tenantId, sessionId, SourceType.WordLive, null, path, null, true)
                .GetAwaiter().GetResult();
        if (!success)
            throw new InvalidOperationException($"Failed to register the Word live source: {error}");
    }

    /// <summary>Back to a plain local file source (watched again).</summary>
    public void UnbindWordLive(string tenantId, string sessionId, string path, bool autoSync)
    {
        SetSource(tenantId, sessionId, SourceType.LocalFile, null, path, null, autoSync);
    }

    /// <summary>
    /// After external changes were pulled from Word into the session, record that
    /// state as the mirror baseline so it is not pushed back.
    /// </summary>
    public void AfterExternalSync(string tenantId, string sessionId, byte[] sessionBytes)
    {
        if (IsWordLive(tenantId, sessionId))
            LiveMirror!.ResetBaseline(tenantId, sessionId, sessionBytes);
    }
}
