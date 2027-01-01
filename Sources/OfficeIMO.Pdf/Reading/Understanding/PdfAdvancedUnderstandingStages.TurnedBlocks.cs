namespace OfficeIMO.Pdf;

internal static partial class PdfAdvancedUnderstandingStages {
    private sealed partial class AdvancedPageSegmentationStage {
        private const double UprightAngle = 2D;

        /// <summary>
        /// Lays out text that is turned against the page, such as a slanted note or a column of vertical writing on an
        /// upright page, in its own direction. By their place on the page its lines would be read backwards or sideways.
        /// </summary>
        private static void AddTurnedBlocks(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingLine> lines,
            HashSet<int> remaining, List<PdfUnderstandingRegion> regions) {
            // The order a recognition provider gave its lines stands.
            TurnedLine[] turned = remaining.Where(index => Math.Abs(lines[index].RotationDegrees) > UprightAngle &&
                    !(lines[index].SourceKind == PdfLogicalContentSourceKind.Ocr && lines[index].SourceSequence.HasValue))
                .Select(index => new TurnedLine(index, lines[index])).ToArray();
            if (turned.Length < 2) return;
            context.ConsumeWork(turned.Length);
            turned = CopyAndSort(context, turned, static (first, second) => {
                int angle = first.Angle.CompareTo(second.Angle);
                if (angle != 0) return angle;
                int normal = second.Normal.CompareTo(first.Normal);
                return normal != 0 ? normal : first.Index.CompareTo(second.Index);
            });
            for (int start = 0, end; start < turned.Length; start = end) {
                for (end = start + 1; end < turned.Length && turned[end].Angle == turned[start].Angle;) end++;
                if (end - start > 1) AddTurnedBlocks(context, lines, new ArraySegment<TurnedLine>(turned, start, end - start).ToArray(), remaining, regions);
            }
        }

        private static void AddTurnedBlocks(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingLine> lines,
            TurnedLine[] turned, HashSet<int> remaining, List<PdfUnderstandingRegion> regions) {
            // Paragraphs of one block stand up to two lines apart.
            const double Reach = 3D;
            int[] parent = Enumerable.Range(0, turned.Length).ToArray();
            double maximumFontSize = turned.Max(static line => line.Source.FontSize);
            for (int first = 0; first < turned.Length; first++) {
                for (int second = first + 1; second < turned.Length; second++) {
                    context.ConsumeWork();
                    double across = turned[first].Normal - turned[second].Normal;
                    if (across > maximumFontSize * Reach) break;
                    double fontSize = Math.Max(turned[first].Source.FontSize, turned[second].Source.FontSize);
                    double along = Math.Max(turned[first].Start - turned[second].End, turned[second].Start - turned[first].End);
                    if (across <= fontSize * Reach && along <= fontSize * 2D) Union(parent, first, second);
                }
            }
            foreach (IGrouping<int, int> block in Enumerable.Range(0, turned.Length).GroupBy(index => Find(parent, index))) {
                TurnedLine[] members = block.Select(index => turned[index]).ToArray();
                if (members.Length < 2) continue;
                AddTurnedBlock(context, members, regions);
                foreach (TurnedLine member in members) remaining.Remove(member.Index);
            }
        }

        private static void AddTurnedBlock(PdfUnderstandingPageContext context, TurnedLine[] members, List<PdfUnderstandingRegion> regions) {
            double angle = members.Average(static member => member.Source.RotationDegrees), radians = angle * Math.PI / 180D;
            double cosine = Math.Cos(radians), sine = Math.Sin(radians);
            double left = members.Min(static member => member.Start), bottom = members.Min(static member => member.Normal);
            var sources = new Dictionary<PdfUnderstandingWord, PdfUnderstandingWord>();
            var owners = new Dictionary<PdfUnderstandingWord, PdfUnderstandingLine>();
            var upright = new List<PdfUnderstandingLine>(members.Length);
            foreach (TurnedLine member in members) {
                context.ConsumeWork(member.Source.Words.Count);
                PdfUnderstandingWord[] words = member.Source.Words.Select(Turn).ToArray();
                foreach (PdfUnderstandingWord word in words) owners.Add(word, member.Source);
                upright.Add(new PdfUnderstandingLine(words, member.Source.Text, member.Source.Confidence, member.Source.Evidence, member.Source.SourceKind,
                    member.Source.SourceSequence, member.Source.BlockId, member.Source.ParagraphId, member.Source.LineId));
            }
            upright.Sort(static (first, second) => second.BaselineY.CompareTo(first.BaselineY));
            var blockRegions = new List<PdfUnderstandingRegion>();
            AddTextRegions(context, upright, new HashSet<int>(Enumerable.Range(0, upright.Count)), blockRegions);
            double width = members.Max(static member => member.End) - left, height = members.Max(static member => member.Normal) - bottom;
            var id = new object();
            foreach (PdfUnderstandingRegion region in PdfRecursiveXyCutReadingOrderStage.OrderInVisualFrame(context, blockRegions, width, height, inOwnFrame: true)) {
                regions.Add(new PdfUnderstandingRegion(region.Lines.Select(line => CreateLineSubset(context, owners[line.Words[0]],
                    line.Words.Select(word => sources[word]).ToArray())).ToArray(), region.Confidence, region.Evidence) { TurnedBlock = id });
            }

            PdfUnderstandingWord Turn(PdfUnderstandingWord word) {
                (double start, double end) = GetProjectedAlongBounds(word, radians);
                double normal = cosine * word.BaselineY - sine * WordAnchorX(word, radians);
                var turnedWord = new PdfUnderstandingWord(word.Text, start - left, end - left, normal - bottom, word.FontSize,
                    NormalizeAngle(word.RotationDegrees - angle), word.SourceRuns, word.Confidence, word.Evidence, end - start, sourceSequence: word.SourceSequence);
                sources.Add(turnedWord, word);
                return turnedWord;
            }
        }

        private readonly struct TurnedLine {
            internal TurnedLine(int index, PdfUnderstandingLine source) {
                Index = index;
                Source = source;
                // Lines of one block can differ by a rounding error or a slightly uneven scan.
                Angle = (int)Math.Round(source.RotationDegrees / UprightAngle);
                double radians = Angle * UprightAngle * Math.PI / 180D;
                double start = double.PositiveInfinity, end = double.NegativeInfinity, normal = 0D;
                foreach (PdfUnderstandingWord word in source.Words) {
                    (double wordStart, double wordEnd) = GetProjectedAlongBounds(word, radians);
                    start = Math.Min(start, wordStart);
                    end = Math.Max(end, wordEnd);
                    normal += Math.Cos(radians) * word.BaselineY - Math.Sin(radians) * WordAnchorX(word, radians);
                }
                Start = start;
                End = end;
                Normal = normal / source.Words.Count;
            }

            internal int Index { get; }
            internal PdfUnderstandingLine Source { get; }
            internal int Angle { get; }
            internal double Start { get; }
            internal double End { get; }
            internal double Normal { get; }
        }
    }
}
