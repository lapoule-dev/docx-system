using System.ComponentModel;
using System.Text.Json;
using System.Text.Json.Nodes;
using Grpc.Core;
using ModelContextProtocol;
using ModelContextProtocol.Server;
using DocxMcp.Helpers;
using DocxMcp.Word;
using DocxMcp.Word.Live;

namespace DocxMcp.Tools;

/// <summary>
/// Live mirror of a session into Microsoft Word: COM on Windows, or the docx-mcp
/// Office.js add-in + docx-word-bridge (Windows, Mac). Registered where available.
/// </summary>
[McpServerToolType]
public sealed class WordLiveTools
{
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };

    [McpServerTool(Name = "word_open"), Description(
        "Show a document session live in Microsoft Word (desktop, local server). Opens the file in Word " +
        "(or finds it if already open) and makes Word display the session. From then on every edit " +
        "(patches, styles, comments, undo/redo...) is pushed into Word right away, recorded in the " +
        "edit history as usual, and Word scrolls to the change. Edits the user makes in Word show up " +
        "as external changes (get_external_changes / sync_external_changes). The file is not written " +
        "by this server while mirrored: save from Word, or with document_save.")]
    public static string WordOpen(
        TenantScope tenant,
        SyncManager sync,
        [Description("Session ID of the document.")] string doc_id,
        [Description("Path of the .docx to show in Word. Defaults to the session's source file. " +
                     "Created from the session if it does not exist.")] string? path = null,
        [Description("After each change: 'scroll' (select it and scroll to it, default), " +
                     "'front' (also bring Word to the foreground) or 'none'.")] string focus = "scroll",
        [Description("Turn Word's Track Changes on (true) or off (false); unchanged if omitted.")] bool? track_changes = null)
    {
        try
        {
            var mirror = RequireMirror(sync);
            var focusMode = ParseFocus(focus);

            using var session = tenant.Sessions.Get(doc_id);
            var target = path ?? session.SourcePath
                ?? throw new McpException("This session has no file yet: pass 'path' (where to save it for Word).");
            target = Path.GetFullPath(target);
            var bytes = session.ToBytes();

            if (!File.Exists(target))
            {
                Directory.CreateDirectory(Path.GetDirectoryName(target)!);
                File.WriteAllBytes(target, bytes);
            }

            var bound = mirror.Bind(tenant.TenantId, doc_id, target, bytes, focusMode, track_changes);
            sync.BindWordLive(tenant.TenantId, doc_id, bound.DocumentPath);

            return new JsonObject
            {
                ["success"] = true,
                ["doc_id"] = doc_id,
                ["word_document"] = bound.DocumentPath,
                ["content_replaced"] = bound.ContentReplaced,
                ["blocks"] = bound.Blocks,
                ["focus"] = focusMode.ToString().ToLowerInvariant(),
                ["message"] = bound.ContentReplaced
                    ? "Word now shows the session (one undo step in Word restores its previous content)."
                    : "Word already showed the session.",
            }.ToJsonString(JsonOptions);
        }
        catch (RpcException ex) { throw GrpcErrorHelper.Wrap(ex, $"opening '{doc_id}' in Word"); }
        catch (KeyNotFoundException) { throw GrpcErrorHelper.WrapNotFound(doc_id); }
        catch (McpException) { throw; }
        catch (Exception ex) { throw new McpException(ex.Message, ex); }
    }

    [McpServerTool(Name = "word_close"), Description(
        "Stop mirroring a session into Microsoft Word. Word and the document stay open. " +
        "The session goes back to its file as source (auto-saved and watched as before).")]
    public static string WordClose(
        TenantScope tenant,
        SyncManager sync,
        [Description("Session ID of the document.")] string doc_id,
        [Description("Save the document in Word before detaching (default false).")] bool save = false)
    {
        try
        {
            var mirror = RequireMirror(sync);
            var state = mirror.GetState(tenant.TenantId, doc_id)
                ?? throw new McpException($"Session '{doc_id}' is not mirrored into Word.");

            if (save)
                mirror.SaveInWord(tenant.TenantId, doc_id);

            mirror.Unbind(tenant.TenantId, doc_id);
            sync.UnbindWordLive(tenant.TenantId, doc_id, state.DocumentPath, autoSync: true);

            return new JsonObject
            {
                ["success"] = true,
                ["doc_id"] = doc_id,
                ["word_document"] = state.DocumentPath,
                ["saved_in_word"] = save,
                ["message"] = "Mirror stopped. While Word keeps the file open, saving it from here may fail: " +
                              "close it in Word first.",
            }.ToJsonString(JsonOptions);
        }
        catch (RpcException ex) { throw GrpcErrorHelper.Wrap(ex, $"closing the Word mirror of '{doc_id}'"); }
        catch (McpException) { throw; }
        catch (Exception ex) { throw new McpException(ex.Message, ex); }
    }

    [McpServerTool(Name = "word_status"), Description(
        "State of the live Word mirror of a session: Word document, focus mode, whether the user " +
        "edited the document in Word since the last push, and the outcome of the last push.")]
    public static string WordStatus(
        TenantScope tenant,
        SyncManager sync,
        [Description("Session ID of the document.")] string doc_id)
    {
        try
        {
            var mirror = RequireMirror(sync);
            var state = mirror.GetState(tenant.TenantId, doc_id);
            if (state is null || !sync.IsWordLive(tenant.TenantId, doc_id))
            {
                return new JsonObject { ["doc_id"] = doc_id, ["mirrored"] = false }.ToJsonString(JsonOptions);
            }

            var changedInWord = mirror.HasWordChanged(tenant.TenantId, doc_id);
            var result = new JsonObject
            {
                ["doc_id"] = doc_id,
                ["mirrored"] = true,
                ["word_document"] = state.DocumentPath,
                ["focus"] = state.Focus.ToString().ToLowerInvariant(),
                ["blocks"] = state.Fingerprints.Count,
                ["edited_in_word"] = changedInWord || state.Diverged,
                ["last_update"] = state.UpdatedAt.ToString("O"),
                ["last_message"] = state.LastMessage,
            };
            if (changedInWord || state.Diverged)
                result["hint"] = "Call get_external_changes, then sync_external_changes to bring Word's edits into the session.";
            return result.ToJsonString(JsonOptions);
        }
        catch (McpException) { throw; }
        catch (Exception ex) { throw new McpException(ex.Message, ex); }
    }

    [McpServerTool(Name = "word_focus"), Description(
        "Change how Word follows the edits of a mirrored session: 'scroll' (select and scroll to " +
        "each change), 'front' (also bring Word to the foreground) or 'none'.")]
    public static string WordSetFocus(
        TenantScope tenant,
        SyncManager sync,
        [Description("Session ID of the document.")] string doc_id,
        [Description("'scroll', 'front' or 'none'.")] string focus)
    {
        try
        {
            var mode = ParseFocus(focus);
            RequireMirror(sync).SetFocus(tenant.TenantId, doc_id, mode);
            return $"Word focus for '{doc_id}' set to {mode.ToString().ToLowerInvariant()}.";
        }
        catch (McpException) { throw; }
        catch (Exception ex) { throw new McpException(ex.Message, ex); }
    }

    private static WordLiveMirror RequireMirror(SyncManager sync) =>
        sync.LiveMirror ?? throw new McpException(
            "Live Word mirroring needs Microsoft Word on this machine (Windows, or Mac with the docx-mcp add-in) and the local stdio server.");

    internal static DocxMcp.Word.WordFocus ParseFocus(string? focus) => (focus ?? "scroll").Trim().ToLowerInvariant() switch
    {
        "scroll" or "" => DocxMcp.Word.WordFocus.Scroll,
        "front" => DocxMcp.Word.WordFocus.Front,
        "none" => DocxMcp.Word.WordFocus.None,
        _ => throw new McpException($"Unknown focus '{focus}': use scroll, front or none."),
    };
}
