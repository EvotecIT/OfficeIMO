namespace OfficeIMO.Pdf;

/// <summary>
/// Orders page regions by recursively partitioning whitespace into horizontal bands and vertical columns.
/// </summary>
internal sealed class PdfRecursiveXyCutReadingOrderStage : IPdfReadingOrderStage {
    private const int MaxDepth = 64;
    private const int MaxInterlockedRegions = 120;

    /// <inheritdoc />
    public IReadOnlyList<PdfUnderstandingRegion> Order(
        PdfUnderstandingPageContext context,
        IReadOnlyList<PdfUnderstandingRegion> regions) {
        Guard.NotNull(context, nameof(context));
        (double width, double height) = context.GetVisualSize();
        return OrderInVisualFrame(context, regions, width, height);
    }

    internal static IReadOnlyList<PdfUnderstandingRegion> OrderInVisualFrame(
        PdfUnderstandingPageContext context,
        IReadOnlyList<PdfUnderstandingRegion> regions,
        double visualPageWidth,
        double visualPageHeight,
        bool inOwnFrame = false) {
        Guard.NotNull(context, nameof(context));
        Guard.NotNull(regions, nameof(regions));
        if (regions.Count <= 1) {
            context.ThrowIfCancellationRequested();
            return regions.ToArray();
        }
        if (regions.All(static region => region.Lines.All(static line =>
                line.SourceKind == PdfLogicalContentSourceKind.Ocr && line.SourceSequence.HasValue))) {
            context.ConsumeWork(regions.Count);
            return regions
                .OrderBy(static region => region.Lines.Min(static line => line.SourceSequence!.Value))
                .ToArray();
        }

        Dictionary<object, List<PdfUnderstandingRegion>>? blocks = null;
        var boxes = new List<RegionBox>(regions.Count);
        foreach (PdfUnderstandingRegion region in regions) {
            context.ConsumeWork();
            if (region.TurnedBlock is { } block) {
                // The first region of a turned block takes the place of all of them.
                if ((blocks ??= new Dictionary<object, List<PdfUnderstandingRegion>>()).TryGetValue(block, out List<PdfUnderstandingRegion>? members)) {
                    members.Add(region);
                    continue;
                }
                blocks.Add(block, new List<PdfUnderstandingRegion> { region });
            }
            boxes.Add(RegionBox.From(context, region, visualPageHeight, inOwnFrame));
        }
        if (blocks is not null) {
            for (int index = 0; index < boxes.Count; index++) {
                if (boxes[index].Region.TurnedBlock is not { } block) continue;
                foreach (PdfUnderstandingRegion member in blocks[block].Skip(1)) {
                    boxes[index] = boxes[index].Including(RegionBox.From(context, member, visualPageHeight, inOwnFrame));
                }
            }
        }
        double medianFontSize = Median(boxes.Select(static box => box.FontSize));
        double minimumHorizontalGap = Math.Max(6D, medianFontSize * 0.8D);
        // Region boxes already hold whole paragraphs, so their gaps can be
        // narrower than the page-level gutter option.
        double minimumVerticalGap = Math.Min(
            Math.Max(context.LayoutOptions.MinGutterWidth.ToPoints(), medianFontSize * 1.5D),
            Math.Max(9D, medianFontSize * 1.5D));
        PdfReadingDirection direction = PdfTextDirectionAnalysis.ResolveDominant(
            context.LayoutOptions.ReadingDirection,
            regions.SelectMany(static region => region.Lines).Select(static line => line.Text));
        bool rightToLeft = direction == PdfReadingDirection.RightToLeft;
        var ordered = new List<PdfUnderstandingRegion>(regions.Count);

        AppendPartition(
            context,
            boxes,
            ordered,
            minimumHorizontalGap,
            minimumVerticalGap,
            context.LayoutOptions.ForceSingleColumn,
            visualPageWidth,
            rightToLeft,
            depth: 0);

        if (!inOwnFrame && context.ReadingFrame is { Angle: 270 }) PutHeadingBeforeVerticalWriting(ordered, boxes);
        PreserveOcrProviderRegionOrder(context, ordered);
        if (blocks is not null) {
            ordered = ordered.SelectMany(region => region.TurnedBlock is { } block
                ? blocks[block] : (IEnumerable<PdfUnderstandingRegion>)new[] { region }).ToList();
        }

        return ordered.ToArray();
    }

    // A page of vertical writing is read in the frame of its columns, where a horizontal heading above them stands on its side
    // and, when it starts at the left edge of the page, below all of them.
    private static void PutHeadingBeforeVerticalWriting(List<PdfUnderstandingRegion> ordered, List<RegionBox> boxes) {
        List<RegionBox> columns = boxes.FindAll(static box => box.Region.TurnedBlock is null && box.Region.Lines.All(static line => Math.Abs(line.RotationDegrees) <= 2D));
        if (columns.Count == 0 || columns.Count == boxes.Count) return;
        int letters = 0, ideographs = 0;
        foreach (char character in columns.SelectMany(static box => box.Region.Lines).SelectMany(static line => line.Text)) {
            if (!char.IsLetter(character)) continue;
            letters++;
            if (PdfVerticalText.IsUprightCharacter(character)) ideographs++;
        }
        if (ideographs * 2 < letters || letters == 0) return;
        double start = columns.Min(static box => box.Left);
        var headings = new HashSet<PdfUnderstandingRegion>(boxes.Where(box => box.Right <= start && box.Region.Lines.All(static line =>
            Math.Abs(line.RotationDegrees - 90D) <= 2D)).Select(static box => box.Region));
        if (headings.Count == 0) return;
        PdfUnderstandingRegion[] first = ordered.Where(headings.Contains).ToArray();
        ordered.RemoveAll(headings.Contains);
        ordered.InsertRange(0, first);
    }

    private static void PreserveOcrProviderRegionOrder(
        PdfUnderstandingPageContext context,
        List<PdfUnderstandingRegion> ordered) {
        var slots = new List<int>();
        var providerOrdered = new List<(int Sequence, PdfUnderstandingRegion Region)>();
        for (int index = 0; index < ordered.Count; index++) {
            context.ConsumeWork();
            PdfUnderstandingRegion region = ordered[index];
            if (!region.Lines.All(static line => line.SourceKind == PdfLogicalContentSourceKind.Ocr) ||
                !region.Lines.Any(static line => line.SourceSequence.HasValue)) continue;
            slots.Add(index);
            providerOrdered.Add((
                region.Lines.Where(static line => line.SourceSequence.HasValue)
                    .Min(static line => line.SourceSequence!.Value),
                region));
        }
        if (slots.Count < 2) return;
        providerOrdered.Sort(static (left, right) => left.Sequence.CompareTo(right.Sequence));
        for (int index = 0; index < slots.Count; index++) ordered[slots[index]] = providerOrdered[index].Region;
    }

    private static void AppendPartition(
        PdfUnderstandingPageContext context,
        IReadOnlyList<RegionBox> boxes,
        List<PdfUnderstandingRegion> ordered,
        double minimumHorizontalGap,
        double minimumVerticalGap,
        bool forceSingleColumn,
        double pageWidth,
        bool rightToLeft,
        int depth) {
        context.ConsumeWork();
        if (boxes.Count == 0) {
            return;
        }

        if (boxes.Count == 1) {
            ordered.Add(boxes[0].Region);
            return;
        }

        if (depth >= MaxDepth) {
            AppendFallback(boxes, ordered, rightToLeft);
            return;
        }

        WhitespaceCut? horizontal = FindBestCut(context, boxes, horizontal: true, minimumHorizontalGap);
        WhitespaceCut? vertical = forceSingleColumn
            ? null
            : FindColumnCut(context, boxes, minimumVerticalGap);
        if (!forceSingleColumn &&
            TryAppendSpanningEdgeRegion(
                context,
                boxes,
                ordered,
                minimumHorizontalGap,
                minimumVerticalGap,
                pageWidth,
                rightToLeft,
                depth)) {
            return;
        }
        WhitespaceCut? selected = SelectCut(context, boxes, horizontal, vertical);
        if (!selected.HasValue) {
            if (!forceSingleColumn && TryAppendInterlockedColumns(context, boxes, ordered, rightToLeft)) return;
            AppendFallback(boxes, ordered, rightToLeft);
            return;
        }

        WhitespaceCut cut = selected.Value;
        var first = new List<RegionBox>();
        var second = new List<RegionBox>();
        for (int index = 0; index < boxes.Count; index++) {
            context.ConsumeWork();
            RegionBox box = boxes[index];
            double center = cut.Horizontal
                ? (box.Bottom + box.Top) / 2D
                : (box.Left + box.Right) / 2D;
            if (center < cut.Midpoint) {
                first.Add(box);
            } else {
                second.Add(box);
            }
        }

        if (first.Count == 0 || second.Count == 0) {
            AppendFallback(boxes, ordered, rightToLeft);
            return;
        }

        if (cut.Horizontal) {
            AppendPartition(context, second, ordered, minimumHorizontalGap, minimumVerticalGap, forceSingleColumn, pageWidth, rightToLeft, depth + 1);
            AppendPartition(context, first, ordered, minimumHorizontalGap, minimumVerticalGap, forceSingleColumn, pageWidth, rightToLeft, depth + 1);
        } else {
            IReadOnlyList<RegionBox> leading = rightToLeft ? second : first;
            IReadOnlyList<RegionBox> trailing = rightToLeft ? first : second;
            AppendPartition(context, leading, ordered, minimumHorizontalGap, minimumVerticalGap, forceSingleColumn, pageWidth, rightToLeft, depth + 1);
            AppendPartition(context, trailing, ordered, minimumHorizontalGap, minimumVerticalGap, forceSingleColumn, pageWidth, rightToLeft, depth + 1);
        }
    }

    private static WhitespaceCut? SelectCut(
        PdfUnderstandingPageContext context,
        IReadOnlyList<RegionBox> boxes,
        WhitespaceCut? horizontal,
        WhitespaceCut? vertical) {
        if (!vertical.HasValue) return horizontal;
        // Text wholly above the other side is one flow with an indent, such as a list and the lines after it.
        if (IsStackedAcrossCut(boxes, vertical.Value)) return horizontal;
        if (!horizontal.HasValue) return vertical;
        return HasVerticalOverlapAcrossCut(context, boxes, vertical.Value) ||
               HasRepeatedRowAlignmentAcrossCut(context, boxes, vertical.Value)
            ? vertical
            : horizontal;
    }

    private static bool IsStackedAcrossCut(IReadOnlyList<RegionBox> boxes, WhitespaceCut verticalCut) {
        RegionBox[] first = boxes.Where(box => (box.Left + box.Right) / 2D < verticalCut.Midpoint).ToArray();
        RegionBox[] second = boxes.Where(box => (box.Left + box.Right) / 2D >= verticalCut.Midpoint).ToArray();
        if (first.Length == 0 || second.Length == 0) return false;
        // Centres, as tight line boxes can touch or overlap between neighbouring lines.
        return first.Max(Center) < second.Min(Center) || second.Max(Center) < first.Min(Center);

        static double Center(RegionBox box) => (box.Bottom + box.Top) / 2D;
    }

    private static bool HasRepeatedRowAlignmentAcrossCut(
        PdfUnderstandingPageContext context,
        IReadOnlyList<RegionBox> boxes,
        WhitespaceCut verticalCut) {
        context.ConsumeWork(boxes.Count);
        double rowTolerance = Math.Max(18D, Median(boxes.Select(static box => box.FontSize)) * 3D);
        double[] firstSide = boxes
            .Where(box => (box.Left + box.Right) / 2D < verticalCut.Midpoint)
            .Select(static box => (box.Bottom + box.Top) / 2D)
            .OrderBy(static center => center)
            .ToArray();
        double[] secondSide = boxes
            .Where(box => (box.Left + box.Right) / 2D >= verticalCut.Midpoint)
            .Select(static box => (box.Bottom + box.Top) / 2D)
            .OrderBy(static center => center)
            .ToArray();
        if (firstSide.Length < 2 || secondSide.Length < 2) return false;

        int firstIndex = 0;
        int secondIndex = 0;
        int alignedRows = 0;
        while (firstIndex < firstSide.Length && secondIndex < secondSide.Length) {
            context.ConsumeWork();
            double difference = firstSide[firstIndex] - secondSide[secondIndex];
            if (Math.Abs(difference) <= rowTolerance) {
                alignedRows++;
                if (alignedRows >= 2) return true;
                firstIndex++;
                secondIndex++;
            } else if (difference < 0D) {
                firstIndex++;
            } else {
                secondIndex++;
            }
        }

        return false;
    }

    private static bool HasVerticalOverlapAcrossCut(PdfUnderstandingPageContext context, IReadOnlyList<RegionBox> boxes, WhitespaceCut verticalCut) {
        var firstSide = new List<Interval>();
        var secondSide = new List<Interval>();
        for (int index = 0; index < boxes.Count; index++) {
            context.ConsumeWork();
            RegionBox box = boxes[index];
            var interval = new Interval(box.Bottom, box.Top);
            if ((box.Left + box.Right) / 2D < verticalCut.Midpoint) {
                firstSide.Add(interval);
            } else {
                secondSide.Add(interval);
            }
        }

        firstSide.Sort(static (first, second) => first.Start.CompareTo(second.Start));
        secondSide.Sort(static (first, second) => first.Start.CompareTo(second.Start));
        int firstIndex = 0;
        int secondIndex = 0;
        while (firstIndex < firstSide.Count && secondIndex < secondSide.Count) {
            context.ConsumeWork();
            Interval first = firstSide[firstIndex];
            Interval second = secondSide[secondIndex];
            if (Math.Min(first.End, second.End) > Math.Max(first.Start, second.Start)) {
                return true;
            }

            if (first.End <= second.End) {
                firstIndex++;
            } else {
                secondIndex++;
            }
        }

        return false;
    }

    private static WhitespaceCut? FindBestCut(
        PdfUnderstandingPageContext context,
        IReadOnlyList<RegionBox> boxes,
        bool horizontal,
        double minimumGap) {
        context.ConsumeWork(boxes.Count);
        // Narrow cuts need prose on both sides; short labels and numeric cells
        // retain the ordinary threshold and their existing row order.
        if (!horizontal && IsMostlyProse(boxes)) {
            minimumGap = Math.Min(minimumGap, Math.Max(6D, Median(boxes.Select(static box => box.FontSize)) * 0.8D));
        }
        Interval[] intervals = boxes
            .Select(box => horizontal
                ? new Interval(box.Bottom, box.Top)
                : new Interval(box.Left, box.Right))
            .OrderBy(static interval => interval.Start)
            .ThenBy(static interval => interval.End)
            .ToArray();
        if (intervals.Length < 2) {
            return null;
        }

        double occupiedEnd = intervals[0].End;
        WhitespaceCut? best = null;
        for (int index = 1; index < intervals.Length; index++) {
            context.ConsumeWork();
            Interval interval = intervals[index];
            double gap = interval.Start - occupiedEnd;
            if (gap >= minimumGap && (!best.HasValue || gap > best.Value.Size)) {
                best = new WhitespaceCut(horizontal, occupiedEnd, interval.Start);
            }
            occupiedEnd = Math.Max(occupiedEnd, interval.End);
        }

        return best;
    }

    // Marks, equation numbers and page numbers among the paragraphs do not make a gutter wider.
    private static bool IsMostlyProse(IReadOnlyList<RegionBox> boxes) {
        long prose = 0, total = 0;
        foreach (RegionBox box in boxes) {
            total += box.TextLength;
            if (box.HasProse) prose += box.TextLength;
        }
        return prose * 10 >= total * 9;
    }

    /// <summary>
    /// The gap between columns. Newspapers and official records can set theirs as close as a wide space, which counts
    /// only between two columns of many lines of text.
    /// </summary>
    private static WhitespaceCut? FindColumnCut(PdfUnderstandingPageContext context, IReadOnlyList<RegionBox> boxes, double minimumGap) {
        const int MinimumProseLines = 10;
        if (FindBestCut(context, boxes, horizontal: false, minimumGap) is { } cut) return cut;
        if (boxes.Sum(static box => box.ProseLines) < MinimumProseLines * 2 ||
            FindBestCut(context, boxes, horizontal: false, Math.Max(3D, Median(boxes.Select(static box => box.FontSize)) * 0.5D)) is not { } narrow) return null;
        return CountProse(before: true) >= MinimumProseLines && CountProse(before: false) >= MinimumProseLines ? narrow : null;

        int CountProse(bool before) => boxes.Where(box => (box.Left + box.Right) / 2D < narrow.Midpoint == before)
            .Sum(static box => box.ProseLines);
    }

    private static bool TryAppendSpanningEdgeRegion(
        PdfUnderstandingPageContext context,
        IReadOnlyList<RegionBox> boxes,
        List<PdfUnderstandingRegion> ordered,
        double minimumHorizontalGap,
        double minimumVerticalGap,
        double pageWidth,
        bool rightToLeft,
        int depth) {
        foreach (RegionBox candidate in GetEdgeCandidates(context, boxes)) {
            context.ConsumeWork(boxes.Count);
            RegionBox[] remaining = boxes.Where(box => !ReferenceEquals(box.Region, candidate.Region)).ToArray();
            if (remaining.Length < 2) continue;

            double candidateCenter = (candidate.Bottom + candidate.Top) / 2D;
            bool beforeRemaining = remaining.All(box => (box.Bottom + box.Top) / 2D < candidateCenter);
            bool afterRemaining = remaining.All(box => (box.Bottom + box.Top) / 2D > candidateCenter);
            if (!beforeRemaining && !afterRemaining) continue;
            // A column beside another one is not a band above or below it, even when its centre is slightly higher.
            if (remaining.Any(box => IsBeside(candidate, box))) continue;

            WhitespaceCut? columnCut = FindColumnCut(context, remaining, minimumVerticalGap);
            bool spansColumnGap = columnCut.HasValue &&
                                  candidate.Left <= columnCut.Value.Start &&
                                  candidate.Right >= columnCut.Value.End;
            double candidateHorizontalCenter = (candidate.Left + candidate.Right) / 2D;
            bool isCenteredEdgeBand = columnCut.HasValue &&
                                      candidate.Right > columnCut.Value.Start && candidate.Left < columnCut.Value.End &&
                                      Math.Abs(candidateHorizontalCenter - (pageWidth / 2D)) <= Math.Max(12D, pageWidth * 0.12D);
            // Vertical separation alone cannot distinguish a column continuation from a page-wide band.
            if (!spansColumnGap && !isCenteredEdgeBand) {
                continue;
            }

            if (beforeRemaining) ordered.Add(candidate.Region);
            AppendPartition(context, remaining, ordered, minimumHorizontalGap, minimumVerticalGap, false, pageWidth, rightToLeft, depth + 1);
            if (afterRemaining) ordered.Add(candidate.Region);
            return true;
        }

        return false;
    }

    private static bool IsBeside(RegionBox first, RegionBox second) {
        if (first.Left < second.Right && second.Left < first.Right) return false;
        double overlap = Math.Min(first.Top, second.Top) - Math.Max(first.Bottom, second.Bottom);
        return overlap > Math.Min(first.Top - first.Bottom, second.Top - second.Bottom) / 2D &&
               overlap > Math.Max(first.FontSize, second.FontSize) * 2D;
    }

    // Only a box whose vertical centre is strictly above, or strictly below, every other region can
    // be an edge band. Testing every box made each partition quadratic and a page with many short
    // regions exhausted its work budget; the two extremes keep the original top-down candidate order.
    private static IEnumerable<RegionBox> GetEdgeCandidates(
        PdfUnderstandingPageContext context,
        IReadOnlyList<RegionBox> boxes) {
        context.ConsumeWork(boxes.Count);
        int highest = -1;
        int lowest = -1;
        double highestCenter = double.NegativeInfinity;
        double lowestCenter = double.PositiveInfinity;
        for (int index = 0; index < boxes.Count; index++) {
            double center = (boxes[index].Bottom + boxes[index].Top) / 2D;
            if (double.IsNaN(center)) return boxes.OrderByDescending(static box => box.Top);
            if (highest < 0 || center > highestCenter) {
                highest = index;
                highestCenter = center;
            }
            if (lowest < 0 || center < lowestCenter) {
                lowest = index;
                lowestCenter = center;
            }
        }

        var candidates = new List<int>(2);
        if (IsStrictExtreme(boxes, highest, highestCenter)) candidates.Add(highest);
        if (lowest != highest && IsStrictExtreme(boxes, lowest, lowestCenter)) candidates.Add(lowest);
        // Same order as a stable descending sort by Top.
        candidates.Sort((left, right) => {
            int byTop = boxes[right].Top.CompareTo(boxes[left].Top);
            return byTop != 0 ? byTop : left.CompareTo(right);
        });
        return candidates.Select(index => boxes[index]);
    }

    private static bool IsStrictExtreme(IReadOnlyList<RegionBox> boxes, int candidate, double center) {
        PdfUnderstandingRegion region = boxes[candidate].Region;
        for (int index = 0; index < boxes.Count; index++) {
            if (index == candidate || ReferenceEquals(boxes[index].Region, region)) continue;
            if ((boxes[index].Bottom + boxes[index].Top) / 2D == center) return false;
        }
        return true;
    }

    /// <summary>
    /// Orders columns that no straight cut separates, as on a newspaper page whose articles interlock. A region follows
    /// the regions above it in its own column, and a column follows the one before it unless something between them
    /// runs across both.
    /// </summary>
    private static bool TryAppendInterlockedColumns(
        PdfUnderstandingPageContext context,
        IReadOnlyList<RegionBox> boxes,
        List<PdfUnderstandingRegion> ordered,
        bool rightToLeft) {
        if (boxes.Count < 6 || boxes.Count > MaxInterlockedRegions || !IsMostlyProse(boxes)) return false;
        RegionBox[] sorted = boxes.OrderByDescending(static box => box.Top)
            .ThenBy(box => rightToLeft ? -box.Right : box.Left).ToArray();
        var preceding = new List<int>[sorted.Length];
        bool sideBySide = false;
        for (int index = 0; index < sorted.Length; index++) {
            preceding[index] = new List<int>();
            for (int other = 0; other < sorted.Length; other++) {
                context.ConsumeWork();
                if (index == other) continue;
                if (OverlapsAcross(sorted[index], sorted[other])) {
                    if (Middle(sorted[other]) > Middle(sorted[index])) preceding[index].Add(other);
                } else if (rightToLeft ? sorted[other].Left > sorted[index].Left : sorted[other].Left < sorted[index].Left) {
                    if (!IsSeparated(sorted[index], sorted[other])) preceding[index].Add(other);
                    sideBySide |= IsBeside(sorted[index], sorted[other]);
                }
            }
        }
        if (!sideBySide) return false;

        // Depth first without recursion, so that a cycle between overlapping regions still ends.
        var state = new byte[sorted.Length];
        var pending = new Stack<int>();
        for (int start = 0; start < sorted.Length; start++) {
            pending.Push(start);
            while (pending.Count > 0) {
                int current = pending.Peek();
                if (state[current] == 0) {
                    state[current] = 1;
                    List<int> before = preceding[current];
                    context.ConsumeWork(before.Count + 1);
                    for (int index = before.Count - 1; index >= 0; index--) {
                        if (state[before[index]] == 0) pending.Push(before[index]);
                    }
                    continue;
                }
                pending.Pop();
                if (state[current] == 2) continue;
                state[current] = 2;
                ordered.Add(sorted[current].Region);
            }
        }
        return true;

        bool IsSeparated(RegionBox first, RegionBox second) {
            double low = Math.Min(Middle(first), Middle(second)), high = Math.Max(Middle(first), Middle(second));
            context.ConsumeWork(sorted.Length);
            foreach (RegionBox box in sorted) {
                double middle = Middle(box);
                if (middle > low && middle < high && OverlapsAcross(box, first) && OverlapsAcross(box, second)) return true;
            }
            return false;
        }

        static double Middle(RegionBox box) => (box.Bottom + box.Top) / 2D;
        static bool OverlapsAcross(RegionBox first, RegionBox second) =>
            Math.Min(first.Right, second.Right) - Math.Max(first.Left, second.Left) >
            Math.Max(1.5D, Math.Min(first.Right - first.Left, second.Right - second.Left) * 0.05D);
    }

    private static void AppendFallback(
        IReadOnlyList<RegionBox> boxes,
        List<PdfUnderstandingRegion> ordered,
        bool rightToLeft) {
        foreach (RegionBox box in boxes
                     .OrderByDescending(static box => box.Top)
                     .ThenBy(box => rightToLeft ? -box.Right : box.Left)
                     .ThenByDescending(static box => box.Bottom)) {
            ordered.Add(box.Region);
        }
    }

    private static double Median(IEnumerable<double> values) {
        double[] ordered = values.OrderBy(static value => value).ToArray();
        if (ordered.Length == 0) {
            return 0D;
        }
        int middle = ordered.Length / 2;
        return ordered.Length % 2 == 0
            ? (ordered[middle - 1] + ordered[middle]) / 2D
            : ordered[middle];
    }

    private readonly struct RegionBox {
        private RegionBox(
            PdfUnderstandingRegion region,
            double left,
            double right,
            double bottom,
            double top,
            double fontSize) {
            Region = region;
            Left = left;
            Right = right;
            Bottom = bottom;
            Top = top;
            FontSize = fontSize;
            // Read once here, because every cut asks for them again.
            TextLength = PdfUnicodeScalarAnalysis.CountScalars(region.Text);
            ProseLines = region.Lines.Count(static line =>
                line.Words.Count >= 3 && line.Words.Count(static word => PdfUnicodeScalarAnalysis.ContainsLetter(word.Text)) * 2 >= line.Words.Count);
        }

        internal PdfUnderstandingRegion Region { get; }
        internal double Left { get; }
        internal double Right { get; }
        internal double Bottom { get; }
        internal double Top { get; }
        internal double FontSize { get; }
        internal int TextLength { get; }
        internal int ProseLines { get; }
        internal bool HasProse => ProseLines > 0;

        internal RegionBox Including(RegionBox other) => new RegionBox(Region, Math.Min(Left, other.Left), Math.Max(Right, other.Right),
            Math.Min(Bottom, other.Bottom), Math.Max(Top, other.Top), Math.Max(FontSize, other.FontSize),
            TextLength + other.TextLength, ProseLines + other.ProseLines);

        private RegionBox(PdfUnderstandingRegion region, double left, double right, double bottom, double top, double fontSize, int textLength, int proseLines) {
            Region = region;
            Left = left;
            Right = right;
            Bottom = bottom;
            Top = top;
            FontSize = fontSize;
            TextLength = textLength;
            ProseLines = proseLines;
        }

        internal static RegionBox From(
            PdfUnderstandingPageContext context,
            PdfUnderstandingRegion region,
            double visualPageHeight,
            bool inOwnFrame) {
            PdfLogicalVisualBounds[] directBounds = region.Lines
                .Select(static line => line.VisualBounds)
                .Where(static bounds => bounds is not null)
                .Cast<PdfLogicalVisualBounds>()
                .ToArray();
            if (directBounds.Length == region.Lines.Count) {
                double visualLeft = directBounds.Min(static bounds => bounds.Left);
                double visualTop = directBounds.Min(static bounds => bounds.Top);
                double visualRight = directBounds.Max(static bounds => bounds.Right);
                double visualBottom = directBounds.Max(static bounds => bounds.Bottom);
                return new RegionBox(
                    region,
                    visualLeft,
                    visualRight,
                    visualPageHeight - visualBottom,
                    visualPageHeight - visualTop,
                    Math.Max(1D, region.Lines.Max(static line => line.FontSize)));
            }
            (double left, double right, double bottom, double top, double fontSize) = GetSourceBounds(region);
            if (inOwnFrame) return new RegionBox(region, left, right, bottom, top, fontSize);
            PdfVisualBounds visual = context.ToVisualBounds(left, bottom, right, top);
            return new RegionBox(
                region,
                visual.Left,
                visual.Right,
                visualPageHeight - visual.Bottom,
                visualPageHeight - visual.Top,
                fontSize);
        }
    }

    internal static (double Left, double Right, double Bottom, double Top, double FontSize) GetSourceBounds(
        PdfUnderstandingRegion region) {
        double fontSize = Math.Max(1D, region.Lines.Max(static line => line.FontSize));
        double left = region.XStart;
        double right = Math.Max(region.XStart, region.XEnd);
        double bottom = region.YBottom - (fontSize * 0.25D);
        double top = region.YTop + (fontSize * 0.8D);

        foreach (PdfUnderstandingWord word in region.Lines.SelectMany(static line => line.Words)) {
            PdfTextSpan? sourceRun = word.SourceRuns.Count > 0 ? word.SourceRuns[0] : null;
            double wordFontSize = Math.Max(1D, word.FontSize);
            double radians = word.RotationDegrees * Math.PI / 180D;
            double alongX = Math.Cos(radians);
            double alongY = Math.Sin(radians);
            double normalX = -alongY;
            double normalY = alongX;
            double advance = GetWordAdvance(word, sourceRun, alongX, wordFontSize);
            double startX = alongX >= 0D ? word.XStart : word.XEnd;
            double startY = word.BaselineY;
            double endX = startX + (alongX * advance);
            double endY = startY + (alongY * advance);
            ExpandBounds(startX, startY, normalX, normalY, wordFontSize, ref left, ref right, ref bottom, ref top);
            ExpandBounds(endX, endY, normalX, normalY, wordFontSize, ref left, ref right, ref bottom, ref top);
        }

        return (left, right, bottom, top, fontSize);
    }

    private static double GetWordAdvance(
        PdfUnderstandingWord word,
        PdfTextSpan? sourceRun,
        double alongX,
        double fontSize) {
        if (word.Advance is double explicitAdvance && explicitAdvance > 0.001D) {
            return explicitAdvance;
        }
        double horizontalExtent = Math.Abs(word.XEnd - word.XStart);
        if (horizontalExtent > 0.001D && Math.Abs(alongX) > 0.05D) {
            return horizontalExtent / Math.Abs(alongX);
        }

        if (sourceRun is not null && sourceRun.Advance > 0D && !string.IsNullOrEmpty(sourceRun.Text)) {
            int sourceScalars = PdfUnicodeScalarAnalysis.CountScalars(sourceRun.Text);
            int wordScalars = PdfUnicodeScalarAnalysis.CountScalars(word.Text);
            return sourceRun.Advance * wordScalars / sourceScalars;
        }

        return PdfUnicodeScalarAnalysis.CountScalars(word.Text) * fontSize * 0.55D;
    }

    private static void ExpandBounds(
        double x,
        double y,
        double normalX,
        double normalY,
        double fontSize,
        ref double left,
        ref double right,
        ref double bottom,
        ref double top) {
        ExpandPoint(x - (normalX * fontSize * 0.25D), y - (normalY * fontSize * 0.25D), ref left, ref right, ref bottom, ref top);
        ExpandPoint(x + (normalX * fontSize * 0.8D), y + (normalY * fontSize * 0.8D), ref left, ref right, ref bottom, ref top);
    }

    private static void ExpandPoint(
        double x,
        double y,
        ref double left,
        ref double right,
        ref double bottom,
        ref double top) {
        left = Math.Min(left, x);
        right = Math.Max(right, x);
        bottom = Math.Min(bottom, y);
        top = Math.Max(top, y);
    }

    private readonly struct Interval {
        internal Interval(double start, double end) {
            Start = start;
            End = end;
        }

        internal double Start { get; }
        internal double End { get; }
    }

    private readonly struct WhitespaceCut {
        internal WhitespaceCut(bool horizontal, double start, double end) {
            Horizontal = horizontal;
            Start = start;
            End = end;
        }

        internal bool Horizontal { get; }
        internal double Start { get; }
        internal double End { get; }
        internal double Size => End - Start;
        internal double Midpoint => (Start + End) / 2D;
    }
}
