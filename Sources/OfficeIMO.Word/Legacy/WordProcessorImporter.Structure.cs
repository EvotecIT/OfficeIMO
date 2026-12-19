using OfficeIMO.Legacy;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word.Legacy;

internal static partial class WordProcessorImporter {
    private static void ValidateProjectedRunningStories(LegacyWordModel model, LegacyImportLimits limits,
        int bodyTextCharacters, CancellationToken cancellation) {
        long projectedCharacters = bodyTextCharacters;
        long projectedItems = 0;
        long projectedResourceBytes = 0;
        var costs = new Dictionary<LegacyWordHeaderFooter, (long Characters, long Items, long ResourceBytes)>();
        foreach (LegacyWordSection section in Sections(model)) {
            cancellation.ThrowIfCancellationRequested();
            foreach (LegacyWordHeaderFooter story in section.HeadersAndFooters) {
                cancellation.ThrowIfCancellationRequested();
                if (!costs.TryGetValue(story, out var cost)) {
                    long characters = 0, items = 1, resources = 0;
                    foreach (LegacyWordParagraph paragraph in story.Paragraphs) {
                        cancellation.ThrowIfCancellationRequested();
                        items += 1 + paragraph.Runs.Count;
                        foreach (LegacyWordRun run in paragraph.Runs) {
                            characters += run.TextLength;
                            resources += run.Image?.PngBytes.Length ?? 0;
                        }
                    }
                    cost = (characters, items, resources);
                    costs.Add(story, cost);
                }
                if (cost.Characters > limits.MaxTextCharacters - projectedCharacters)
                    throw new OfficeLimitExceededException("legacy-import", "MaxTextCharacters", limits.MaxTextCharacters, message: "Legacy word running-story projection exceeds the configured text-character limit.");
                if (cost.Items > limits.MaxItems - projectedItems)
                    throw new OfficeLimitExceededException("legacy-import", "MaxItems", limits.MaxItems, message: "Legacy word running-story projection exceeds the configured item limit.");
                if (cost.ResourceBytes > limits.MaxResourceBytes - projectedResourceBytes)
                    throw new OfficeLimitExceededException("legacy-import", "MaxResourceBytes", limits.MaxResourceBytes, message: "Legacy word running-story projection exceeds the configured resource-byte limit.");
                projectedCharacters += cost.Characters;
                projectedItems += cost.Items;
                projectedResourceBytes += cost.ResourceBytes;
            }
        }
    }

    private static IReadOnlyList<LegacyWordSection> Sections(LegacyWordModel model) {
        if (model.Sections.Count > 0) return model.Sections;
        var section = new LegacyWordSection();
        section.Blocks.AddRange(model.Paragraphs);
        return new[] { section };
    }

    private static void ProjectSections(LegacyWordModel model, WordDocument document,
        IDictionary<string, string> styleIds, ISet<string> usedStyleIds,
        IReadOnlyDictionary<string, LegacyWordStyle> recoveredStyles, CancellationToken cancellation) {
        IReadOnlyList<LegacyWordSection> sections = Sections(model);
        bool hasStories = sections.Any(section => section.HeadersAndFooters.Count > 0);
        bool oddEven = sections.Any(section => section.HeadersAndFooters.Any(story => story.Occurrence != WordProcessorHeaderFooterOccurrence.All));
        for (int index = 0; index < sections.Count; index++) {
            cancellation.ThrowIfCancellationRequested();
            LegacyWordSection source = sections[index];
            WordSection target = index == 0 ? document.Sections[0] :
                document.AddSection(source.StartsNewPage ? WordSectionBreakType.NextPage : WordSectionBreakType.Continuous);
            if (source.WidthPoints.HasValue) target.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points((checked((uint)Twips(source.WidthPoints.Value))) / 20D);
            if (source.HeightPoints.HasValue) target.PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points((checked((uint)Twips(source.HeightPoints.Value))) / 20D);
            if (source.LeftPoints.HasValue) target.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Points((checked((uint)Twips(source.LeftPoints.Value))) / 20D);
            if (source.RightPoints.HasValue) target.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points((checked((uint)Twips(source.RightPoints.Value))) / 20D);
            if (source.TopPoints.HasValue) target.PageSetup.Margins.Top = global::OfficeIMO.OfficeLength.Points((Twips(source.TopPoints.Value)) / 20D);
            if (source.BottomPoints.HasValue) target.PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points((Twips(source.BottomPoints.Value)) / 20D);
            WordList? list = null;
            foreach (LegacyWordBlock block in source.Blocks) {
                cancellation.ThrowIfCancellationRequested();
                if (block is LegacyWordParagraph paragraph) {
                    WordParagraph projected;
                    if (paragraph.IsList) {
                        list ??= document.AddList(WordListStyle.Bulleted);
                        projected = list.AddItem(string.Empty, Math.Max(0, Math.Min(8, paragraph.ListLevel)));
                    } else { list = null; projected = target.AddParagraph(); }
                    ProjectParagraph(paragraph, projected, document, styleIds, usedStyleIds, recoveredStyles, cancellation, model);
                } else if (block is LegacyWordTable table) {
                    list = null;
                    ProjectTable(table, target, model, document, styleIds, usedStyleIds, recoveredStyles, cancellation);
                }
            }
            if (source.Blocks.Count == 0) target.AddParagraph();
            if (hasStories) ProjectStories(source, target, oddEven, model, document, styleIds, usedStyleIds, recoveredStyles, cancellation);
        }
    }

    private static void ProjectTable(LegacyWordTable source, WordSection section, LegacyWordModel model, WordDocument document,
        IDictionary<string, string> styleIds, ISet<string> usedStyleIds,
        IReadOnlyDictionary<string, LegacyWordStyle> recoveredStyles, CancellationToken cancellation) {
        int columns = source.ColumnWidthsPoints.Count > 0 ? source.ColumnWidthsPoints.Count : source.Rows.Max(row => row.Cells.Count);
        WordTable table = section.AddTable(source.Rows.Count, columns, WordTableStyle.TableNormal);
        table.LayoutMode = WordTableLayoutMode.Fixed;
        // Filling cells never adds or removes rows, so one row list serves the whole table.
        IReadOnlyList<WordTableRow> tableRows = table.Rows;
        for (int row = 0; row < source.Rows.Count; row++) {
            cancellation.ThrowIfCancellationRequested();
            WordTableRow tableRow = tableRows[row];
            tableRow.RepeatHeaderRow = source.Rows[row].IsHeader;
            IReadOnlyList<WordTableCell> cells = tableRow.Cells;
            for (int column = 0; column < source.Rows[row].Cells.Count; column++) {
                LegacyWordTableCell sourceCell = source.Rows[row].Cells[column];
                WordTableCell cell = cells[column];
                if (column < source.ColumnWidthsPoints.Count) {
                    cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Points(source.ColumnWidthsPoints[column]));
                }
                for (int paragraph = 0; paragraph < sourceCell.Paragraphs.Count; paragraph++) {
                    cancellation.ThrowIfCancellationRequested();
                    WordParagraph target = paragraph == 0 ? cell.Paragraphs[0] : cell.AddParagraph();
                    ProjectParagraph(sourceCell.Paragraphs[paragraph], target, document, styleIds, usedStyleIds, recoveredStyles, cancellation, model);
                }
            }
        }
    }

    private static void ProjectStories(LegacyWordSection source, WordSection target, bool oddEven, LegacyWordModel model,
        WordDocument document, IDictionary<string, string> styleIds, ISet<string> usedStyleIds,
        IReadOnlyDictionary<string, LegacyWordStyle> recoveredStyles, CancellationToken cancellation) {
        // Every section receives its own parts, including blanks for discontinued stories. This prevents
        // DOCX inheritance from keeping a cancelled header or sharing a changed header with an earlier section.
        OfficeXmlNode section = target.EditSectionNode();
        section.RemoveChildren(W, "headerReference");
        section.RemoveChildren(W, "footerReference");
        if (oddEven) target.PageSetup.DifferentOddAndEvenPages = true;
        foreach (bool footer in new[] { false, true }) {
            foreach (OfficeHeaderFooterKind type in oddEven ? new[] { OfficeHeaderFooterKind.Default, OfficeHeaderFooterKind.Even } : new[] { OfficeHeaderFooterKind.Default }) {
                cancellation.ThrowIfCancellationRequested();
                WordHeaderFooter part = footer ? target.PageSetup.GetOrCreateFooter(type) : target.PageSetup.GetOrCreateHeader(type);
                foreach (WordParagraph old in part.Paragraphs.ToList()) old.Remove();
                foreach (LegacyWordHeaderFooter story in source.HeadersAndFooters.Where(story => story.IsFooter == footer &&
                    (story.Occurrence == WordProcessorHeaderFooterOccurrence.All ||
                        story.Occurrence == (type == OfficeHeaderFooterKind.Even ? WordProcessorHeaderFooterOccurrence.Even : WordProcessorHeaderFooterOccurrence.Odd)))) {
                    foreach (LegacyWordParagraph paragraph in story.Paragraphs)
                        ProjectParagraph(paragraph, part.AddParagraph(), document, styleIds, usedStyleIds, recoveredStyles, cancellation, model);
                }
                if (part.Paragraphs.Count == 0) part.AddParagraph();
            }
        }
    }

    private static void ProjectNote(LegacyWordModel model, int index, WordParagraph anchor, WordDocument document,
        IDictionary<string, string> styleIds, ISet<string> usedStyleIds,
        IReadOnlyDictionary<string, LegacyWordStyle> recoveredStyles, CancellationToken cancellation) {
        if (index < 0 || index >= model.Notes.Count) throw new InvalidDataException("A recovered note anchor is outside the note collection.");
        LegacyWordNote note = model.Notes[index];
        WordParagraph reference = note.Kind == WordProcessorNoteKind.Footnote ? anchor.AddFootnote(string.Empty).Paragraph : anchor.AddEndnote(string.Empty).Paragraph;
        IReadOnlyList<WordParagraph> paragraphs = (note.Kind == WordProcessorNoteKind.Footnote ? reference.Footnote!.Paragraphs : reference.Endnote!.Paragraphs)
            ?? throw new InvalidDataException("The projected note has no paragraphs.");
        WordParagraph target = paragraphs[0];
        for (int i = 0; i < note.Paragraphs.Count; i++) {
            cancellation.ThrowIfCancellationRequested();
            if (i > 0) target = target.AddParagraph();
            ProjectParagraph(note.Paragraphs[i], target, document, styleIds, usedStyleIds, recoveredStyles, cancellation, model);
        }
    }

    private static int Twips(double points) => checked((int)Math.Round(points * 20, MidpointRounding.AwayFromZero));
}
