namespace OfficeIMO.Pdf;

/// <summary>
/// The show commands one font program built for shaped runs it was asked to paint again. Glyph runs are cached
/// and shared by every fork of an embedded font, so the memo lives on the fork that pinned the command's glyphs;
/// a run never keeps a finished document's font program alive.
/// </summary>
internal sealed class PdfTextShowCommandMemo {
    private const int Limit = 1024;
    private readonly object _lock = new();
    private readonly PdfRecentEntryCache<PdfGlyphRun, PdfTextShowCommand> _commands = new(Limit);

    internal bool TryGet(PdfGlyphRun run, out PdfTextShowCommand command) {
        lock (_lock) return _commands.TryGetValue(run, out command);
    }

    internal PdfTextShowCommand Remember(PdfGlyphRun run, PdfTextShowCommand command) {
        lock (_lock) _commands.Set(run, command);
        return command;
    }
}
