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
            string text = string.Join("\n", result.Document.Paragraphs.Select(paragraph => paragraph.ToPlainText()));
            bool rich = result.Document.Blocks.Any(block => block is not RtfParagraph)
                || result.Document.Paragraphs.Any(paragraph => paragraph.ListId.HasValue || paragraph.Inlines.Any(inline =>
                    inline is not RtfRun run || run.Bold || run.Italic || run.Underline || run.Strikethrough
                    || run.ForegroundColorIndex is > 0 || run.HighlightColorIndex is > 0))
                || result.Diagnostics.Any(diagnostic => diagnostic.Severity == RtfDiagnosticSeverity.Warning);
            task.Notes = text;
            task.NativeTaskNotes = new ProjectNativeTaskNotes(source, text, rich);
        } catch (Exception exception) when (exception is InvalidDataException or RtfReadLimitException or NotSupportedException) {
            task.HasUnreadableNativeNotes = true;
            document.AddReadDiagnostic(new ProjectDiagnostic(UnreadableCode, ProjectDiagnosticSeverity.Warning,
                "The task note is retained in the native source because its RTF could not be decoded.", Location(task)));
        }
    }

    internal static void AssessPlainText(ProjectDocument document, List<ProjectDiagnostic> diagnostics, CancellationToken token) {
        foreach (ProjectTask task in document.AllTasks) {
            token.ThrowIfCancellationRequested();
            string location = Location(task);
            if (task.Notes == null && task.HasUnreadableNativeNotes) {
                diagnostics.Add(new ProjectDiagnostic(UnreadableCode, ProjectDiagnosticSeverity.Warning,
                    "The undecoded native note cannot be included in the text output.", location, OfficeConversionLossKind.Omission));
            } else if (task.NativeTaskNotes is { _hasRichFeatures: true } native && StringComparer.Ordinal.Equals(native.Text, task.Notes)) {
                diagnostics.Add(new ProjectDiagnostic("PROJECT_NATIVE_RTF_NOTES_FORMATTING", ProjectDiagnosticSeverity.Warning,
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
        return RtfDocument.LoadResult(source.Slice(0, length).Copy(), new RtfLoadOptions {
            DeferBinaryPayloads = true
        }, token);
    }

    private static string Location(ProjectTask task) => $"/Task[UID={task.Uid}]/Notes";
}
