using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Diagnostics;

namespace OfficeIMO.Project;

/// <summary>Keeps the native RTF together with its plain-text interchange projection.</summary>
internal sealed class ProjectNativeNotes {
    internal static (uint Data, uint Presence, string Kind) Fields(IProjectNoteOwner owner) => owner switch {
        ProjectTask => (0x0b40000f, 0x0b4000c7, "Task"),
        ProjectResource => (0x0c400014, 0x0c400054, "Resource"),
        ProjectAssignment => (0x0f400047, 0x0f400046, "Assignment"),
        _ => throw new ArgumentException("Unsupported native note owner.", nameof(owner))
    };

    internal static void ReadRecord(ProjectDocument document, IProjectNoteOwner owner, ProjectNativeRecord record, CancellationToken token) {
        bool modern = document.NativeInfo!.Profile.HasExtendedRecords;
        if (!modern && owner is not ProjectTask) return;
        var fields = Fields(owner);
        if (record.Value(fields.Data) is ProjectNativeValue note && (!modern || record.Boolean(fields.Presence) != false))
            Read(document, owner, note, token);
    }

    private const int MaxNoteBytes = 16 * 1024 * 1024;
    private const string UnreadableCode = "PROJECT_NATIVE_RTF_NOTES_UNREADABLE";
    private readonly ProjectNativeValue _source;
    private readonly bool _hasRichFeatures;

    private ProjectNativeNotes(ProjectNativeValue source, string text, bool hasRichFeatures) {
        _source = source;
        Text = text;
        _hasRichFeatures = hasRichFeatures;
    }

    internal string Text { get; }
    internal byte[] CopySource() => _source.Copy();

    internal RtfDocument ReadDocument(CancellationToken token) => Load(_source, token).Document;

    internal static bool TryEncode(IProjectNoteOwner owner, CancellationToken token, out byte[]? bytes, out ProjectNativeNotes? saved) {
        bytes = null;
        saved = null;
        if (owner.Note.Unreadable) return false;
        string? text = owner.Notes;
        if (text == null) return true;
        if (text.Length == 0 || text.Length > MaxNoteBytes) return false;
        int paragraphs = 1;
        foreach (char character in text) {
            if (character == '\n') {
                if (++paragraphs > 4096) return false;
            } else if (char.IsControl(character)) return false;
        }
        var native = owner.Note.Native;
        if (native != null && native.Text == text) {
            saved = native;
            bytes = native.CopySource();
            return true;
        }
        try {
            using var document = native == null ? RtfDocument.Create() : native.ReadDocument(token);
            if (!EditParagraphs(document, text.Split('\n'), token)) return false;
            return Encode(document, text, token, out bytes, out saved);
        } catch (Exception ex) when (ex is InvalidDataException or OfficeLimitExceededException { Owner: OfficeLimitOwners.RtfRead } or NotSupportedException) {
            return false;
        }
    }

    internal static ProjectNativeNotes FromRichText(RtfDocument document, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (document.Blocks.Count is < 1 or > 4096 || document.Blocks.Count != document.Paragraphs.Count ||
            document.HeaderFooters.Count > 0 || document.Notes.Count > 0 || document.FileReferences.Count > 0 ||
            document.HtmlEncapsulation != null || document.Sections.Count > 0)
            throw new NotSupportedException("Project notes require 1 to 4,096 formatted text paragraphs.");
        long length = 0;
        foreach (var paragraph in document.Paragraphs) {
            token.ThrowIfCancellationRequested();
            long before = length;
            foreach (var inline in paragraph.Inlines) {
                if (inline is not RtfRun run || !CompatibleText(run, run) || run.Text.Any(char.IsControl))
                    throw new NotSupportedException("Project notes require visible text runs without fields, links or control characters.");
                length += run.Text.Length;
                if (length > MaxNoteBytes) throw new InvalidDataException("Project note exceeds the native text limit.");
            }
            if (before == length) throw new NotSupportedException("Project notes require nonempty paragraphs.");
        }
        if (!Encode(document, ProjectText(document.Blocks), token, out _, out var result))
            throw new InvalidDataException("The formatted note cannot be represented in native Project text.");
        return result!;
    }

    private static bool Encode(RtfDocument document, string text, CancellationToken token,
        out byte[]? bytes, out ProjectNativeNotes? saved) {
        bytes = null;
        saved = null;
        byte[] encoded = document.ToBytes(new RtfSaveOptions { MaxCharacters = MaxNoteBytes }, token);
        if (encoded.Length >= MaxNoteBytes) return false;
        Array.Resize(ref encoded, encoded.Length + 1);
        var source = new ProjectNativeValue(encoded, 0, encoded.Length);
        var result = Load(source, token);
        using var verified = result.Document;
        if (result.Diagnostics.Any(d => d.Severity == RtfDiagnosticSeverity.Error)) return false;
        if (ProjectText(verified.Blocks) != text) return false;
        saved = new ProjectNativeNotes(source, text, HasRichFeatures(result));
        bytes = encoded;
        return true;
    }

    private static bool EditParagraphs(RtfDocument document, string[] lines, CancellationToken token) {
        if (document.HeaderFooters.Count != 0 || document.Notes.Count != 0 || document.Blocks.Count > 4096 ||
            lines.Any(line => line.Length == 0)) return false;
        var original = new string[document.Blocks.Count];
        for (int i = 0; i < original.Length; i++) {
            token.ThrowIfCancellationRequested();
            if (document.Blocks[i] is not RtfParagraph paragraph || paragraph.Inlines.Count == 0 ||
                paragraph.Inlines.Any(item => item is not RtfRun run || !CompatibleText(run, run))) return false;
            original[i] = paragraph.ToPlainText();
            if (original[i].Length == 0) return false;
        }
        if (original.Length == lines.Length) {
            for (int i = 0; i < lines.Length; i++) {
                token.ThrowIfCancellationRequested();
                if (original[i] != lines[i] && !ReplaceLine(document.Paragraphs[i], original[i], lines[i])) return false;
            }
            return true;
        }

        // Only insert or remove a contiguous group when every retained line matches.
        int first = 0, common = Math.Min(original.Length, lines.Length);
        while (first < common && original[first] == lines[first]) first++;
        for (int offset = 1; offset <= common - first; offset++)
            if (original[original.Length - offset] != lines[lines.Length - offset]) return false;
        // Duplicate neighboring text can otherwise remove the wrong formatting.
        if (first > 0 && original[original.Length - common + first - 1] == lines[lines.Length - common + first - 1]) return false;
        for (int i = 0; i < original.Length - common; i++) {
            token.ThrowIfCancellationRequested();
            document.RemoveBlockAt(first);
        }
        for (int i = first; i < first + lines.Length - common; i++) {
            token.ThrowIfCancellationRequested();
            var added = document.InsertParagraph(i).AddText(lines[i]);
            added.FontId = 0;
            added.FontSize = OfficeLength.Points(10);
        }
        return true;
    }

    private static bool ReplaceLine(RtfParagraph paragraph, string original, string line) {
        var runs = paragraph.Inlines.Cast<RtfRun>().ToArray();
        // Unicode escapes can split otherwise identical runs.
        if (runs.All(run => CompatibleText(runs[0], run))) return paragraph.ReplaceText(original, line) == 1;
        int start = 0, suffix = 0, length = Math.Min(original.Length, line.Length);
        while (start < length && line[start] == original[start]) start++;
        while (suffix < length - start && original[original.Length - suffix - 1] == line[line.Length - suffix - 1]) suffix++;
        int end = original.Length - suffix;
        int position = 0;
        foreach (var run in runs) {
            int next = position + run.Text.Length;
            if (start >= position && end <= next) {
                // Insertion exactly between formats has no unique owner.
                if (start == end && (start == position || end == next)) return false;
                run.Text = line.Substring(position, next - position + line.Length - original.Length);
                return true;
            }
            position = next;
        }
        return false;
    }

    private static bool CompatibleText(RtfRun a, RtfRun b) =>
        b.Hyperlink == null && b.Note == null && !b.Hidden && b.RevisionKind == RtfRevisionKind.None &&
        b.CharacterRevisionSaveId == null && b.InsertionRevisionSaveId == null && b.DeletionRevisionSaveId == null &&
        b.UseDefaultCharacterFormatting == a.UseDefaultCharacterFormatting && b.StyleId == a.StyleId &&
        b.DirectBold == a.DirectBold && b.DirectItalic == a.DirectItalic && b.DirectHidden == a.DirectHidden &&
        b.DirectUnderlineStyle == a.DirectUnderlineStyle && b.UnderlineColorIndex == a.UnderlineColorIndex &&
        b.Strikethrough == a.Strikethrough && b.DoubleStrikethrough == a.DoubleStrikethrough &&
        b.Outline == a.Outline && b.Shadow == a.Shadow && b.Emboss == a.Emboss && b.Imprint == a.Imprint &&
        b.CapsStyle == a.CapsStyle && b.VerticalPosition == a.VerticalPosition &&
        b.FontId == a.FontId && b.FontSize == a.FontSize && b.ForegroundColorIndex == a.ForegroundColorIndex &&
        b.HighlightColorIndex == a.HighlightColorIndex && b.CharacterBackgroundColorIndex == a.CharacterBackgroundColorIndex &&
        b.CharacterShadingForegroundColorIndex == a.CharacterShadingForegroundColorIndex &&
        b.CharacterShadingPatternPercent == a.CharacterShadingPatternPercent && b.CharacterShadingPattern == a.CharacterShadingPattern &&
        b.CharacterSpacing == a.CharacterSpacing && b.CharacterScalePercent == a.CharacterScalePercent &&
        b.Kerning == a.Kerning && b.CharacterOffset == a.CharacterOffset &&
        b.Direction == a.Direction && b.LanguageId == a.LanguageId &&
        b.CharacterBorder.Style == a.CharacterBorder.Style && b.CharacterBorder.Width == a.CharacterBorder.Width &&
        b.CharacterBorder.ColorIndex == a.CharacterBorder.ColorIndex;

    private static bool HasRichFeatures(RtfReadResult result) =>
        result.Document.Blocks.Any(block => block is not RtfParagraph) ||
        result.Document.Paragraphs.Any(paragraph => HasRichFormatting(result.Document, paragraph)) ||
        result.Diagnostics.Any(diagnostic => diagnostic.Severity == RtfDiagnosticSeverity.Warning);

    internal static void Read(ProjectDocument document, IProjectNoteOwner owner, ProjectNativeValue source, CancellationToken token) {
        if (source.Length == 0) return;
        try {
            RtfReadResult result = Load(source, token);
            using var decoded = result.Document;
            if (result.Diagnostics.Any(diagnostic => diagnostic.Severity == RtfDiagnosticSeverity.Error))
                throw new InvalidDataException("The RTF reader could not decode the note.");
            string text = ProjectText(decoded.Blocks);

            bool rich = HasRichFeatures(result);
            owner.Notes = text;
            owner.Note.Native = new ProjectNativeNotes(source, text, rich);
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException { Owner: OfficeLimitOwners.RtfRead } or NotSupportedException) {
            owner.Note.Unreadable = true;
            document.AddReadDiagnostic(ProjectDiagnostics.Create(UnreadableCode, OfficeDiagnosticSeverity.Warning,
                "The note is retained in the native source because its RTF could not be decoded.", Location(owner)));
        }
    }

    // RTF group depth does not bound table nesting, so the projection caps it well above what real notes use.
    private const int MaxTableDepth = 64;

    private static string ProjectText(IReadOnlyList<IRtfBlock> blocks, int depth = 0) {
        if (depth > MaxTableDepth) throw new InvalidDataException("The note nests tables too deeply.");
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
            || effective.TabStops.Count > 0 || effective.LeftIndent.GetValueOrDefault() != OfficeLength.Zero
            || effective.RightIndent.GetValueOrDefault() != OfficeLength.Zero || effective.FirstLineIndent.GetValueOrDefault() != OfficeLength.Zero
            || effective.SpaceBefore.GetValueOrDefault() != OfficeLength.Zero || effective.SpaceAfter.GetValueOrDefault() != OfficeLength.Zero
            || effective.BackgroundColorIndex is > 0 || effective.StyleId is > 0) return true;

        int? defaultFont = document.Settings.DefaultFontId ?? document.Fonts.FirstOrDefault()?.Id;
        foreach (IRtfInline inline in paragraph.Inlines) {
            if (inline is not RtfRun run) return true;
            RtfRun format = hasStyles ? document.ResolveRunFormatting(paragraph, run) : run;
            if (format.Bold || format.Italic || format.Underline || format.Strikethrough || format.DoubleStrikethrough
                || format.Hidden || format.Outline || format.Shadow || format.Emboss || format.Imprint
                || format.VerticalPosition != RtfVerticalPosition.Baseline || format.CapsStyle != RtfCapsStyle.None
                || format.FontSize is { } fontSize && fontSize > OfficeLength.Zero && fontSize != OfficeLength.Points(12) || (format.FontId.HasValue && format.FontId != defaultFont)
                || format.ForegroundColorIndex is > 0 || format.HighlightColorIndex is > 0
                || format.CharacterScalePercent is not (null or 100) || format.CharacterOffset.GetValueOrDefault() != OfficeLength.Zero
                || format.Kerning.GetValueOrDefault() != OfficeLength.Zero || format.CharacterBorder.Style != RtfParagraphBorderStyle.None
                || format.CharacterSpacing.GetValueOrDefault() != OfficeLength.Zero || format.CharacterBackgroundColorIndex is > 0 || format.StyleId is > 0 || format.Hyperlink != null) return true;
        }
        return false;
    }

    internal static void AssessPlainText(ProjectDocument document, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        foreach (IProjectNoteOwner owner in document.AllTasks.Cast<IProjectNoteOwner>().Concat(document.Resources).Concat(document.Assignments)) {
            token.ThrowIfCancellationRequested();
            if (owner.Note.Native == null && !owner.Note.Unreadable) continue;
            string location = Location(owner);
            if (owner.Notes == null && owner.Note.Unreadable) {
                diagnostics.Add(ProjectDiagnostics.Create(UnreadableCode, OfficeDiagnosticSeverity.Warning,
                    "The undecoded native note cannot be included in the text output.", location, OfficeConversionLossKind.Omission));
            } else if (owner.Note.Native is { _hasRichFeatures: true } && owner.Notes != null) {
                diagnostics.Add(ProjectDiagnostics.Create("PROJECT_NATIVE_RTF_NOTES_FORMATTING", OfficeDiagnosticSeverity.Warning,
                    "The note is exported as text. Rich note formatting and objects require a native target.", location,
                    OfficeConversionLossKind.Approximation));
            }
        }
    }

    private static RtfReadResult Load(ProjectNativeValue source, CancellationToken token) {
        if (source.Length > MaxNoteBytes || source.Length < 6
            || source.Byte(0) != '{' || source.Byte(1) != '\\' || source.Byte(2) != 'r'
            || source.Byte(3) != 't' || source.Byte(4) != 'f')
            throw new InvalidDataException("The native note is not a bounded RTF document.");

        int length = source.Length;
        while (length > 0 && source.Byte(length - 1) == 0) length--;
        return RtfDocument.Load(source.Slice(0, length).Copy(), new RtfLoadOptions {
            DeferBinaryPayloads = true
        }, token);
    }

    private static string Location(IProjectNoteOwner owner) => $"/{Fields(owner).Kind}[UID={owner.Uid}]/Notes";
}
