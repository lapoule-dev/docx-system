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

        var result = _mirror.Push(Tenant, Session, Docs.Make("A", "B changed", "C", "D"));

        Assert.Equal(PushStatus.Pushed, result.Status);
        Assert.Equal("partial", result.Mode);
        Assert.True(result.Verified);
        Assert.Equal(1, word.ReplaceSpanCalls);
        Assert.Equal(0, word.ReplaceAllCalls);
        Assert.Equal(["A", "B changed", "C", "D"], Docs.Texts(word.CurrentDocx()));
        Assert.Equal(0, word.OpenUndoRecords);
        // Word's selection moved onto the changed block ("A" is 2 chars wide).
        var (span, focus) = word.Focuses[^1];
        Assert.Equal(WordFocus.Scroll, focus);
        Assert.Equal(2, span.Start);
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

        var result = _mirror.Push(Tenant, Session, Docs.Make("A", "B2", "C"));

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
        Assert.Equal("partial", result.Mode);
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
