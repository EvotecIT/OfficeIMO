using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Diagnostics;

namespace OfficeIMO.Project;

/// <summary>Keeps the native RTF together with its plain-text interchange projection.</summary>
internal sealed class ProjectNativeTaskNotes {
    internal const uint FieldId = 0x0b40000f;
    private const int MaxNoteBytes = 16 * 1024 * 1024;
    private const string UnreadableCode = "PROJECT_NATIVE_RTF_NOTES_UNREADABLE";
    private readonly ProjectNativeValue _source;
    private readonly bool _hasRichFeatures;

    private ProjectNativeTaskNotes(ProjectNativeValue source, string text, bool hasRichFeatures) {
        _source = source;
        Text = text;
        _hasRichFeatures = hasRichFeatures;
    }

    internal string Text { get; }
    internal byte[] CopySource() => _source.Copy();

    internal RtfDocument ReadDocument(CancellationToken token) => Load(_source, token).Document;

    internal static void Read(ProjectDocument document, ProjectTask task, ProjectNativeValue source, CancellationToken token) {
        if (source.Length == 0) return;
        try {
            RtfReadResult result = Load(source, token);
            if (result.Diagnostics.Any(diagnostic => diagnostic.Severity == RtfDiagnosticSeverity.Error))
                throw new InvalidDataException("The RTF reader could not decode the note.");
            string text = ProjectText(result.Document.Blocks);
            bool rich = result.Document.Blocks.Any(block => block is not RtfParagraph)
                || result.Document.Paragraphs.Any(paragraph => HasRichFormatting(result.Document, paragraph))
                || result.Diagnostics.Any(diagnostic => diagnostic.Severity == RtfDiagnosticSeverity.Warning);
            task.Notes = text;
            task.NativeTaskNotes = new ProjectNativeTaskNotes(source, text, rich);
        } catch (Exception exception) when (exception is InvalidDataException or RtfReadLimitException or NotSupportedException) {
            task.HasUnreadableNativeNotes = true;
            document.AddReadDiagnostic(ProjectDiagnostics.Create(UnreadableCode, OfficeDiagnosticSeverity.Warning,
                "The task note is retained in the native source because its RTF could not be decoded.", Location(task)));
        }
    }

    // RTF group depth does not bound table nesting, so the projection caps it well above what real notes use.
    private const int MaxTableDepth = 64;

    private static string ProjectText(IReadOnlyList<IRtfBlock> blocks, int depth = 0) {
        if (depth > MaxTableDepth) throw new InvalidDataException("The task note nests tables too deeply.");
        return string.Join("\n", blocks.Select(block => block switch {
            RtfParagraph paragraph => paragraph.ToPlainText(),
            RtfTable table => string.Join("\n", table.Rows.Select(row =>
                string.Join("\t", row.Cells.Select(cell => ProjectText(cell.Blocks, depth + 1))))),
            _ => ""
        }));
    }

    private static bool HasRichFormatting(RtfDocument document, RtfParagraph paragraph) {
        bool hasStyles = document.Styles.Count != 0;
        RtfParagraph effective = hasStyles ? document.ResolveParagraphFormatting(paragraph) : paragraph;
        if (effective.Alignment != RtfTextAlignment.Left || effective.ListId is > 0 || effective.ListText != null
            || effective.TabStops.Count > 0 || effective.LeftIndentTwips.GetValueOrDefault() != 0
            || effective.RightIndentTwips.GetValueOrDefault() != 0 || effective.FirstLineIndentTwips.GetValueOrDefault() != 0
            || effective.SpaceBeforeTwips.GetValueOrDefault() != 0 || effective.SpaceAfterTwips.GetValueOrDefault() != 0
            || effective.BackgroundColorIndex is > 0 || effective.StyleId is > 0) return true;

        int? defaultFont = document.Settings.DefaultFontId ?? document.Fonts.FirstOrDefault()?.Id;
        foreach (IRtfInline inline in paragraph.Inlines) {
            if (inline is not RtfRun run) return true;
            RtfRun format = hasStyles ? document.ResolveRunFormatting(paragraph, run) : run;
            if (format.Bold || format.Italic || format.Underline || format.Strikethrough || format.DoubleStrikethrough
                || format.Hidden || format.Outline || format.Shadow || format.Emboss || format.Imprint
                || format.VerticalPosition != RtfVerticalPosition.Baseline || format.CapsStyle != RtfCapsStyle.None
                || format.FontSize is > 0 and not 12 || (format.FontId.HasValue && format.FontId != defaultFont)
                || format.ForegroundColorIndex is > 0 || format.HighlightColorIndex is > 0
                || format.CharacterBackgroundColorIndex is > 0 || format.StyleId is > 0 || format.Hyperlink != null) return true;
        }
        return false;
    }

    internal static void AssessPlainText(ProjectDocument document, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        foreach (ProjectTask task in document.AllTasks) {
            token.ThrowIfCancellationRequested();
            string location = Location(task);
            if (task.Notes == null && task.HasUnreadableNativeNotes) {
                diagnostics.Add(ProjectDiagnostics.Create(UnreadableCode, OfficeDiagnosticSeverity.Warning,
                    "The undecoded native note cannot be included in the text output.", location, OfficeConversionLossKind.Omission));
            } else if (task.NativeTaskNotes is { _hasRichFeatures: true } native && StringComparer.Ordinal.Equals(native.Text, task.Notes)) {
                diagnostics.Add(ProjectDiagnostics.Create("PROJECT_NATIVE_RTF_NOTES_FORMATTING", OfficeDiagnosticSeverity.Warning,
                    "The task note is exported as text. Rich note formatting and objects require a native target.", location,
                    OfficeConversionLossKind.Approximation));
            }
        }
    }

    private static RtfReadResult Load(ProjectNativeValue source, CancellationToken token) {
        if (source.Length > MaxNoteBytes || source.Length < 6
            || source.Byte(0) != '{' || source.Byte(1) != '\\' || source.Byte(2) != 'r'
            || source.Byte(3) != 't' || source.Byte(4) != 'f')
            throw new InvalidDataException("The native task note is not a bounded RTF document.");

        int length = source.Length;
        while (length > 0 && source.Byte(length - 1) == 0) length--;
        return RtfDocument.Load(source.Slice(0, length).Copy(), new RtfLoadOptions {
            DeferBinaryPayloads = true
        }, token);
    }

    private static string Location(ProjectTask task) => $"/Task[UID={task.Uid}]/Notes";
}
