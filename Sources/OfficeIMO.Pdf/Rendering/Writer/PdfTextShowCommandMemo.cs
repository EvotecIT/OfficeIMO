using System.Runtime.CompilerServices;

namespace OfficeIMO.Pdf;

/// <summary>
/// The show commands one font program built for shaped runs it was asked to paint again. Glyph runs are cached
/// and shared by every fork of an embedded font, so the memo lives on the fork that pinned the command's glyphs;
/// a run never keeps a finished document's font program alive. Runs are held weakly, so a run the shaping caches
/// did not keep (long or uncached text) is released as soon as it is painted instead of waiting in the memo.
/// </summary>
internal sealed class PdfTextShowCommandMemo {
    private readonly ConditionalWeakTable<PdfGlyphRun, PdfTextShowCommand> _commands = new();

    internal bool TryGet(PdfGlyphRun run, out PdfTextShowCommand command) =>
        _commands.TryGetValue(run, out command!);

    internal PdfTextShowCommand Remember(PdfGlyphRun run, PdfTextShowCommand command) {
        lock (_commands) {
            if (_commands.TryGetValue(run, out PdfTextShowCommand? existing)) return existing;
            _commands.Add(run, command);
        }
        return command;
    }
}
