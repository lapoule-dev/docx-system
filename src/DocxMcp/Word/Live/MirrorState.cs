using System.Text.Json;
using System.Text.Json.Serialization;

namespace DocxMcp.Word.Live;

/// <summary>
/// What the live mirror last pushed into Word for one session. Persisted next to
/// the session storage so that every process (MCP server, each CLI command) sees
/// the same baseline. The binding itself (session → Word document) lives in the
/// storage server's sync registry as a WordLive source.
/// </summary>
public sealed class MirrorState
{
    /// <summary>Document.FullName in Word.</summary>
    public string DocumentPath { get; set; } = "";

    /// <summary>Block fingerprints of the session state last mirrored.</summary>
    public List<string> Fingerprints { get; set; } = [];

    /// <summary>Block kinds of the session state last mirrored (to locate blocks in Word).</summary>
    public List<BlockKind> Kinds { get; set; } = [];

    /// <summary>Block shapes (text emptied) of the state last mirrored.</summary>
    public List<string> Shapes { get; set; } = [];

    /// <summary>Run texts of the simple paragraphs of the state last mirrored (null for other blocks).</summary>
    public List<List<string>?> RunTexts { get; set; } = [];

    /// <summary>Content hash of Word's document right after the last push.</summary>
    public string WordHash { get; set; } = "";

    public WordFocus Focus { get; set; } = WordFocus.Scroll;

    /// <summary>Set when Word was edited by the user since the last push.</summary>
    public bool Diverged { get; set; }

    public DateTime UpdatedAt { get; set; }

    public string? LastMessage { get; set; }
}

[JsonSourceGenerationOptions(WriteIndented = true, UseStringEnumConverter = true,
    PropertyNamingPolicy = JsonKnownNamingPolicy.SnakeCaseLower)]
[JsonSerializable(typeof(MirrorState))]
internal partial class MirrorStateJsonContext : JsonSerializerContext { }

/// <summary>JSON files under {storage}/word-live/{tenant}/{session}.json.</summary>
public sealed class MirrorStateStore
{
    private readonly string _root;

    public MirrorStateStore(string storageRoot)
    {
        _root = Path.Combine(storageRoot, "word-live");
    }

    private string FileFor(string tenantId, string sessionId) =>
        Path.Combine(_root, Sanitize(tenantId), Sanitize(sessionId) + ".json");

    private static string Sanitize(string s) =>
        string.Concat(s.Select(c => char.IsLetterOrDigit(c) || c is '-' or '_' ? c : '_'));

    public MirrorState? Load(string tenantId, string sessionId)
    {
        var file = FileFor(tenantId, sessionId);
        if (!File.Exists(file))
            return null;
        try
        {
            return JsonSerializer.Deserialize(File.ReadAllText(file), MirrorStateJsonContext.Default.MirrorState);
        }
        catch (JsonException)
        {
            return null;
        }
    }

    public void Save(string tenantId, string sessionId, MirrorState state)
    {
        state.UpdatedAt = DateTime.UtcNow;
        var file = FileFor(tenantId, sessionId);
        Directory.CreateDirectory(Path.GetDirectoryName(file)!);
        var tmp = file + ".tmp";
        File.WriteAllText(tmp, JsonSerializer.Serialize(state, MirrorStateJsonContext.Default.MirrorState));
        File.Move(tmp, file, overwrite: true);
    }

    public void Delete(string tenantId, string sessionId)
    {
        var file = FileFor(tenantId, sessionId);
        if (File.Exists(file))
            File.Delete(file);
    }
}
