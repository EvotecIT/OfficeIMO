namespace OfficeIMO.Pdf;

internal static partial class PdfDocumentSemanticEnricher {
    private sealed partial class TaggedContentRoleIndex {
        private readonly Dictionary<int, Dictionary<MarkedContentKey, int?>> _paragraphOwnersByPage = new();

        internal void AddParagraphOwner(int pageNumber, MarkedContentKey key, int? owner) {
            if (!_paragraphOwnersByPage.TryGetValue(pageNumber, out Dictionary<MarkedContentKey, int?>? page)) {
                if (!owner.HasValue) return;
                page = new Dictionary<MarkedContentKey, int?>();
                _paragraphOwnersByPage.Add(pageNumber, page);
            }
            // Content claimed by two paragraphs has no single owner.
            page[key] = page.TryGetValue(key, out int? existing) && existing != owner ? null : owner;
        }

        /// <summary>Returns the one paragraph or heading element that owns all of the marked content, or null.</summary>
        internal int? GetParagraphOwner(int pageNumber, PdfReadPage readPage, List<MarkedContentKey> keys) {
            if (!_paragraphOwnersByPage.TryGetValue(pageNumber, out Dictionary<MarkedContentKey, int?>? page)) return null;
            int? owner = null;
            for (int index = 0; index < keys.Count; index++) {
                int? current = Find(page, keys[index]);
                if (!current.HasValue || (owner.HasValue && owner != current)) return null;
                owner = current;
            }
            return owner;

            int? Find(Dictionary<MarkedContentKey, int?> owners, MarkedContentKey key) {
                if (owners.TryGetValue(key, out int? exact)) return exact;
                if (HasExactRoleKey(pageNumber, key)) return null;
                if (!key.ContentStreamObjectNumber.HasValue) {
                    MarkedContentKey? scoped = ResolveUniquePageContentKey(pageNumber, readPage, key.MarkedContentId);
                    return scoped.HasValue && owners.TryGetValue(scoped.Value, out int? found) ? found : null;
                }
                return readPage.IsPageContentStreamObjectNumber(key.ContentStreamObjectNumber) &&
                    owners.TryGetValue(new MarkedContentKey(null, key.MarkedContentId), out int? unscoped) ? unscoped : null;
            }
        }
    }

    /// <summary>Splits a region of body text where the tags start another paragraph.</summary>
    private static bool TrySplitTaggedParagraphs(
        PdfUnderstandingSemanticElement current,
        List<TaggedLineMatch> matches,
        List<PdfUnderstandingSemanticElement> target,
        PdfUnderstandingWorkBudget budget) {
        if (matches.Count < 2 || matches[0].Role.Kind != PdfUnderstandingSemanticKind.Paragraph) return false;
        budget.Consume(matches.Count);
        var starts = new List<int> { 0 };
        for (int index = 1; index < matches.Count; index++) {
            if (StartsTaggedParagraph(current.Region, matches[index - 1], matches[index])) starts.Add(index);
        }
        if (starts.Count == 1) return false;
        // Several short paragraphs that share a size are text, however large; only a line or two can be a title.
        if (current.Kind == PdfUnderstandingSemanticKind.Heading && matches.Count > 2) {
            current = new PdfUnderstandingSemanticElement(current.Region, PdfUnderstandingSemanticKind.Paragraph, current.Confidence, current.Evidence);
        }
        for (int index = 0; index < starts.Count; index++) {
            int last = index + 1 < starts.Count ? starts[index + 1] - 1 : matches.Count - 1;
            target.Add(WithTaggedEvidence(CreateTaggedParagraph(current, starts[index], last), matches[starts[index]]));
        }
        return true;
    }

    /// <summary>
    /// Joins neighbouring text the layout took apart when the tags name one paragraph or heading for all of it. Text in
    /// another column, or further away than widely spaced lines, stays apart: some producers put a whole page in one element.
    /// </summary>
    private static List<PdfUnderstandingSemanticElement> JoinTaggedParagraphs(
        List<PdfUnderstandingSemanticElement> elements,
        Dictionary<PdfUnderstandingLine, int> ownerByLine,
        PdfUnderstandingWorkBudget budget) {
        if (ownerByLine.Count < 2) return elements;
        var joined = new List<PdfUnderstandingSemanticElement>(elements.Count);
        for (int index = 0; index < elements.Count; index++) {
            budget.Consume();
            int last = index;
            while (last + 1 < elements.Count && ContinuesTaggedParagraph(elements[last], elements[last + 1], ownerByLine)) last++;
            if (last == index) {
                joined.Add(elements[index]);
                continue;
            }
            PdfUnderstandingSemanticElement first = elements[index];
            PdfUnderstandingLine[] lines = elements.GetRange(index, last - index + 1).SelectMany(static element => element.Region.Lines).ToArray();
            budget.Consume(lines.Length);
            joined.Add(new PdfUnderstandingSemanticElement(
                new PdfUnderstandingRegion(Array.AsReadOnly(lines), null, first.Region.Evidence),
                first.Kind, first.Confidence, first.Evidence, first.Level));
            index = last;
        }
        return joined;
    }

    private static bool ContinuesTaggedParagraph(
        PdfUnderstandingSemanticElement previous,
        PdfUnderstandingSemanticElement next,
        Dictionary<PdfUnderstandingLine, int> ownerByLine) {
        if (previous.Kind != next.Kind ||
            previous.Kind is not (PdfUnderstandingSemanticKind.Paragraph or PdfUnderstandingSemanticKind.Heading) ||
            previous.Region.Lines.Count == 0 || next.Region.Lines.Count == 0) return false;
        PdfUnderstandingLine above = previous.Region.Lines[previous.Region.Lines.Count - 1];
        PdfUnderstandingLine below = next.Region.Lines[0];
        double size = Math.Max(above.FontSize, below.FontSize);
        double gap = above.BaselineY - below.BaselineY;
        return ownerByLine.TryGetValue(above, out int owner) && ownerByLine.TryGetValue(below, out int nextOwner) && owner == nextOwner &&
            above.RotationDegrees == below.RotationDegrees &&
            gap > size * 0.5D && gap <= size * 3D &&
            Math.Min(previous.Region.XEnd, next.Region.XEnd) > Math.Max(previous.Region.XStart, next.Region.XStart);
    }

    // Some producers tag every printed line as its own paragraph. A full line that runs on in lower case is
    // the same paragraph, whatever its tags say.
    private static bool StartsTaggedParagraph(PdfUnderstandingRegion region, TaggedLineMatch previous, TaggedLineMatch next) {
        if (!previous.ParagraphOwner.HasValue || !next.ParagraphOwner.HasValue ||
            previous.ParagraphOwner == next.ParagraphOwner) return false;
        return !RunsOn(previous.Line, next.Line, region.XStart, region.XEnd);
    }

    private static bool RunsOn(PdfUnderstandingLine previous, PdfUnderstandingLine next, double left, double right) {
        string before = previous.Text.TrimEnd();
        string after = next.Text.TrimStart();
        return before.Length > 0 && after.Length > 0 && char.IsLower(after[0]) &&
            (char.IsLetterOrDigit(before[before.Length - 1]) || before[before.Length - 1] is ',' or '-') &&
            previous.XEnd - left >= (right - left) * 0.85D;
    }

    // Footnotes are set smaller than the text above them. On a page they mostly fill, ordinary body lines look large
    // beside the page median, so their size is compared with the rest of the body instead.
    private static double? BodyFontSizeBesideNotes(
        PdfUnderstandingPageResult page,
        PdfReadPage readPage,
        TaggedNoteIndex? notes,
        PdfUnderstandingWorkBudget budget) {
        if (notes is null || !notes.HasPage(page.PageNumber)) return null;
        var charactersBySize = new Dictionary<double, int>();
        foreach (PdfTextSpan run in page.DecodedRuns) {
            budget.Consume();
            if (!run.MarkedContentId.HasValue || string.IsNullOrWhiteSpace(run.Text) ||
                notes.Find(page.PageNumber, readPage, new MarkedContentKey(run.ContentStreamObjectNumber, run.MarkedContentId.Value)).HasValue) continue;
            double size = Math.Round(run.FontSize, 1);
            charactersBySize[size] = (charactersBySize.TryGetValue(size, out int count) ? count : 0) + run.Text.Length;
        }
        return charactersBySize.Count == 0 ? null : charactersBySize.OrderByDescending(static pair => pair.Value).First().Key;
    }

    private static PdfUnderstandingSemanticElement WithoutNoteSizedHeading(PdfUnderstandingSemanticElement element, double? bodyFontSize) =>
        bodyFontSize.HasValue && element.Kind == PdfUnderstandingSemanticKind.Heading &&
        element.Evidence.Any(static evidence => evidence.Code is "semantic.large-font" or "semantic.local-font-transition") &&
        // A bookmark that names the line confirms the heading whatever its size.
        !element.Evidence.Any(static evidence => evidence.Code == "semantic-outline-heading") &&
        element.Region.Lines.Max(static line => line.FontSize) < bodyFontSize.Value * 1.15D
            ? new PdfUnderstandingSemanticElement(element.Region, PdfUnderstandingSemanticKind.Paragraph, element.Confidence,
                element.Evidence.Where(static evidence => evidence.Code is not ("semantic.large-font" or "semantic.local-font-transition")))
            : element;

    private static int LastLineOfTaggedParagraph(
        IReadOnlyList<PdfUnderstandingLine> lines,
        int first,
        TaggedLineMatch match,
        Dictionary<PdfUnderstandingLine, TaggedLineMatch> matchByLine) {
        if (!match.ParagraphOwner.HasValue || match.ListOwner.HasValue) return first;
        int last = first;
        while (last + 1 < lines.Count && matchByLine.TryGetValue(lines[last + 1], out TaggedLineMatch next) &&
            next.ParagraphOwner == match.ParagraphOwner && !next.ListOwner.HasValue) last++;
        return last;
    }

    private static PdfUnderstandingSemanticElement CreateTaggedParagraph(
        PdfUnderstandingSemanticElement source,
        int first,
        int last) {
        var lines = new PdfUnderstandingLine[last - first + 1];
        for (int index = 0; index < lines.Length; index++) lines[index] = source.Region.Lines[first + index];
        if (lines.Length == 1) return CreateSplitLineElement(source, lines[0]);
        return new PdfUnderstandingSemanticElement(
            new PdfUnderstandingRegion(Array.AsReadOnly(lines), null, source.Region.Evidence),
            source.Kind, source.Confidence, source.Evidence, source.Level);
    }
}
