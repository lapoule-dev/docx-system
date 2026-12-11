using DocxMcp.Word;
using DocxMcp.Word.Live;
using Xunit;

namespace DocxMcp.Tests.Word;

public class WordLiveMirrorTests : IDisposable
{
    private const string Tenant = "t";
    private const string Session = "s1";
    private readonly string _dir = Path.Combine(Path.GetTempPath(), "word-live-" + Guid.NewGuid().ToString("N"));
    private readonly FakeWordAutomation _word = new();
    private readonly WordLiveMirror _mirror;

    public WordLiveMirrorTests()
    {
        _mirror = new WordLiveMirror(_word, new MirrorStateStore(_dir));
    }

    public void Dispose()
    {
        if (Directory.Exists(_dir))
            Directory.Delete(_dir, recursive: true);
    }

    private FakeWordDocument Bind(byte[] session, byte[]? fileOnDisk = null)
    {
        _word.FileOnDisk = fileOnDisk ?? session;
        _mirror.Bind(Tenant, Session, Path.Combine(_dir, "doc.docx"), session, WordFocus.Scroll, null);
        return _word.Document!;
    }

    [Fact]
    public void Bind_loads_the_session_into_Word_when_the_file_differs()
    {
        var word = Bind(Docs.Make("new A", "new B"), fileOnDisk: Docs.Make("old"));

        Assert.Equal(1, word.ReplaceAllCalls);
        Assert.Equal(["new A", "new B"], Docs.Texts(word.CurrentDocx()));
        Assert.Equal(1, word.UndoRecords);
        Assert.False(_mirror.HasWordChanged(Tenant, Session));
    }

    [Fact]
    public void Bind_leaves_Word_alone_when_it_already_shows_the_session()
    {
        var doc = Docs.Make("A", "B");
        var word = Bind(doc);
        Assert.Equal(0, word.ReplaceAllCalls);
    }

    [Fact]
    public void Push_replaces_only_the_changed_block()
    {
        var word = Bind(Docs.Make("A", "B", "C", "D"));

        // Not a plain text edit (a bold run appears): the block is replaced.
        var result = _mirror.Push(Tenant, Session, Docs.Make("A", "RUNS:B | changed", "C", "D"));

        Assert.Equal(PushStatus.Pushed, result.Status);
        Assert.Equal("partial", result.Mode);
        Assert.True(result.Verified);
        Assert.Equal(1, word.ReplaceSpanCalls);
        Assert.Equal(0, word.ReplaceAllCalls);
        Assert.Equal(["A", "B  changed", "C", "D"], Docs.Texts(word.CurrentDocx()));
        Assert.Equal(0, word.OpenUndoRecords);
        // Word's selection moved onto the changed block.
        var (target, focus) = word.Focuses[^1];
        Assert.Equal(WordFocus.Scroll, focus);
        Assert.Equal(new WordTarget(1, 2), target);
    }

    [Fact]
    public void Push_handles_insertions_deletions_and_appends()
    {
        var word = Bind(Docs.Make("A", "B", "C"));

        Assert.Equal(PushStatus.Pushed, _mirror.Push(Tenant, Session, Docs.Make("A", "new", "B", "C")).Status);
        Assert.Equal(["A", "new", "B", "C"], Docs.Texts(word.CurrentDocx()));

        Assert.Equal(PushStatus.Pushed, _mirror.Push(Tenant, Session, Docs.Make("A", "B", "C")).Status);
        Assert.Equal(["A", "B", "C"], Docs.Texts(word.CurrentDocx()));

        Assert.Equal(PushStatus.Pushed, _mirror.Push(Tenant, Session, Docs.Make("A", "B", "C", "end")).Status);
        Assert.Equal(["A", "B", "C", "end"], Docs.Texts(word.CurrentDocx()));

        Assert.Equal(PushStatus.Pushed, _mirror.Push(Tenant, Session, Docs.Make("B", "C", "end")).Status);
        Assert.Equal(["B", "C", "end"], Docs.Texts(word.CurrentDocx()));

        Assert.Equal(0, word.ReplaceAllCalls);
    }

    [Fact]
    public void Text_only_change_in_one_run_is_set_in_place()
    {
        var word = Bind(Docs.Make("A", "RUNS:Hello |world|!"));

        var result = _mirror.Push(Tenant, Session, Docs.Make("A", "RUNS:Hello |there|!"));

        Assert.Equal("text", result.Mode);
        Assert.True(result.Verified);
        Assert.Equal(1, word.SetTextCalls);
        Assert.Equal(0, word.ReplaceSpanCalls);
        Assert.Equal(["A", "Hello there!"], Docs.Texts(word.CurrentDocx()));
        // Selection on the new characters of block 1: after "Hello " (6), "there" (5).
        Assert.Equal(new WordTarget(1, 2, 6, 11), word.Focuses[^1].Target);
    }

    [Fact]
    public void Successive_text_edits_stay_in_place()
    {
        var word = Bind(Docs.Make("RUNS:one two three"));
        Assert.Equal("text", _mirror.Push(Tenant, Session, Docs.Make("RUNS:one 2 three")).Mode);
        Assert.Equal("text", _mirror.Push(Tenant, Session, Docs.Make("RUNS:one 2 3")).Mode);
        Assert.Equal(["one 2 3"], Docs.Texts(word.CurrentDocx()));
        Assert.Equal(0, word.ReplaceSpanCalls);
    }

    [Fact]
    public void Backend_without_character_addressing_replaces_the_block()
    {
        var word = Bind(Docs.Make("A", "RUNS:Hello |world|!"));
        word.SupportsSetText = false;

        var result = _mirror.Push(Tenant, Session, Docs.Make("A", "RUNS:Hello |there|!"));

        Assert.Equal("partial", result.Mode);
        Assert.Equal(1, word.ReplaceSpanCalls);
        Assert.Equal(["A", "Hello there!"], Docs.Texts(word.CurrentDocx()));
    }

    [Fact]
    public void Formatting_change_is_not_a_text_edit()
    {
        var word = Bind(Docs.Make("A", "RUNS:Hello |world"));

        // Same text, different runs/formatting: the paragraph is replaced.
        var result = _mirror.Push(Tenant, Session, Docs.Make("A", "Hello world"));

        Assert.Equal("partial", result.Mode);
        Assert.Equal(0, word.SetTextCalls);
        Assert.Equal(1, word.ReplaceSpanCalls);
    }

    [Fact]
    public void Changes_in_two_runs_replace_the_paragraph()
    {
        var word = Bind(Docs.Make("RUNS:a|b|c"));
        var result = _mirror.Push(Tenant, Session, Docs.Make("RUNS:x|b|y"));
        Assert.Equal("partial", result.Mode);
        Assert.Equal(0, word.SetTextCalls);
        Assert.Equal(["xby"], Docs.Texts(word.CurrentDocx()));
    }

    [Fact]
    public void Removing_blocks_deletes_them_in_Word()
    {
        var word = Bind(Docs.Make("A", "B", "C", "D"));

        var result = _mirror.Push(Tenant, Session, Docs.Make("A", "D"));

        Assert.Equal("partial", result.Mode);
        Assert.Equal(1, word.DeleteSpanCalls);
        Assert.Equal(0, word.ReplaceSpanCalls);
        Assert.Equal(["A", "D"], Docs.Texts(word.CurrentDocx()));
    }

    [Fact]
    public void Removing_the_last_block_keeps_the_final_paragraph_mark()
    {
        var word = Bind(Docs.Make("A", "B"));

        _mirror.Push(Tenant, Session, Docs.Make("A"));

        // The end of the document is never deleted: "A" is replaced by itself instead.
        Assert.Equal(0, word.DeleteSpanCalls);
        Assert.Equal(1, word.ReplaceSpanCalls);
        Assert.Equal(["A"], Docs.Texts(word.CurrentDocx()));
    }

    [Theory]
    [InlineData(new[] { "Hello ", "world" }, new[] { "Hello ", "there" }, 6, 11, "there")]
    [InlineData(new[] { "abc" }, new[] { "abXc" }, 2, 2, "X")]
    [InlineData(new[] { "abc" }, new[] { "ac" }, 1, 2, "")]
    public void TextEdit_finds_the_minimal_character_range(string[] before, string[] after, int start, int end, string text)
    {
        Assert.Equal((start, end, text), BodyBlocks.TextEdit(before, after));
    }

    [Fact]
    public void TextEdit_rejects_multi_run_changes_and_run_count_changes()
    {
        Assert.Null(BodyBlocks.TextEdit(["a", "b"], ["x", "y"]));
        Assert.Null(BodyBlocks.TextEdit(["a"], ["a", "b"]));
        Assert.Null(BodyBlocks.TextEdit(["a"], ["a"]));
    }

    [Fact]
    public void Push_handles_tables()
    {
        var word = Bind(Docs.Make("intro", "TABLE:a|b", "outro"));

        var result = _mirror.Push(Tenant, Session, Docs.Make("intro", "TABLE:a|b2", "outro"));

        Assert.Equal("partial", result.Mode);
        Assert.Equal(["intro", "ab2", "outro"], Docs.Texts(word.CurrentDocx()));
    }

    [Fact]
    public void Push_without_change_does_nothing()
    {
        var doc = Docs.Make("A", "B");
        var word = Bind(doc);
        Assert.Equal(PushStatus.NoChange, _mirror.Push(Tenant, Session, Docs.Make("A", "B")).Status);
        Assert.Equal(0, word.ReplaceSpanCalls);
    }

    [Fact]
    public void Push_refuses_to_overwrite_edits_made_in_Word()
    {
        var word = Bind(Docs.Make("A", "B"));
        word.UserEdits(0, "typed in Word");

        Assert.True(_mirror.HasWordChanged(Tenant, Session));
        var result = _mirror.Push(Tenant, Session, Docs.Make("A", "B by LLM"));

        Assert.Equal(PushStatus.Conflict, result.Status);
        Assert.Equal(["typed in Word", "B"], Docs.Texts(word.CurrentDocx()));
        Assert.True(_mirror.GetState(Tenant, Session)!.Diverged);
    }

    [Fact]
    public void ResetBaseline_accepts_Word_edits_without_pushing_them_back()
    {
        var word = Bind(Docs.Make("A", "B"));
        word.UserEdits(1, "B typed in Word");

        // sync_external_changes: the session now holds Word's content.
        var synced = _mirror.ReadWordBytes(Tenant, Session)!;
        _mirror.ResetBaseline(Tenant, Session, synced);

        Assert.False(_mirror.HasWordChanged(Tenant, Session));
        Assert.Equal(PushStatus.NoChange, _mirror.Push(Tenant, Session, synced).Status);
        Assert.Equal(PushStatus.Pushed, _mirror.Push(Tenant, Session, Docs.Make("A", "B typed in Word", "C")).Status);
        Assert.Equal(["A", "B typed in Word", "C"], Docs.Texts(word.CurrentDocx()));
    }

    [Fact]
    public void Push_falls_back_to_a_full_replace_when_Word_does_not_read_back_as_expected()
    {
        var word = Bind(Docs.Make("A", "B", "C"));
        word.AddEmptyParagraphOnPartialInsert = true;

        var result = _mirror.Push(Tenant, Session, Docs.Make("A", "RUNS:B|2", "C"));

        Assert.Equal("full", result.Mode);
        Assert.True(result.Verified);
        Assert.Equal(1, word.ReplaceAllCalls);
        Assert.Equal(["A", "B2", "C"], Docs.Texts(word.CurrentDocx()));
        Assert.Equal(0, word.OpenUndoRecords);
    }

    [Fact]
    public void Push_reports_when_Word_closed_the_document()
    {
        Bind(Docs.Make("A"));
        _word.IsOpen = false;
        Assert.Equal(PushStatus.NotOpen, _mirror.Push(Tenant, Session, Docs.Make("B")).Status);
    }

    [Fact]
    public void Unbound_session_is_not_pushed()
    {
        Assert.Equal(PushStatus.NotBound, _mirror.Push(Tenant, "other", Docs.Make("A")).Status);
    }

    [Fact]
    public void State_survives_a_new_mirror_instance()
    {
        Bind(Docs.Make("A", "B"));
        var other = new WordLiveMirror(_word, new MirrorStateStore(_dir));
        var result = other.Push(Tenant, Session, Docs.Make("A", "B2"));
        Assert.Equal(PushStatus.Pushed, result.Status);
        Assert.Equal("text", result.Mode);
    }
}

public class BodyBlocksDiffTests
{
    [Theory]
    [InlineData("abc", "abc", -1, -1, -1)]
    [InlineData("abc", "aXc", 1, 2, 2)]
    [InlineData("abc", "abXc", 2, 2, 3)]
    [InlineData("abc", "ac", 1, 2, 1)]
    [InlineData("abc", "abcd", 3, 3, 4)]
    [InlineData("abc", "", 0, 3, 0)]
    [InlineData("aaa", "aa", 2, 3, 2)]
    public void Diff_trims_common_prefix_and_suffix(string before, string after, int start, int beforeEnd, int afterEnd)
    {
        var w = BodyBlocks.Diff(
            before.Select(c => c.ToString()).ToList(),
            after.Select(c => c.ToString()).ToList());
        if (start < 0)
        {
            Assert.Null(w);
            return;
        }
        Assert.Equal(new ChangeWindow(start, beforeEnd, afterEnd), w);
    }

    [Fact]
    public void Widen_turns_insertions_and_deletions_into_replacements()
    {
        Assert.Equal(new ChangeWindow(1, 2, 3), new ChangeWindow(1, 1, 2).Widen(3)); // insert before b
        Assert.Equal(new ChangeWindow(2, 3, 4), new ChangeWindow(3, 3, 4).Widen(3)); // append
        Assert.Equal(new ChangeWindow(1, 3, 2), new ChangeWindow(1, 2, 1).Widen(3)); // delete b
        Assert.Equal(new ChangeWindow(1, 2, 3), new ChangeWindow(1, 2, 3).Widen(3)); // unchanged
    }
}
