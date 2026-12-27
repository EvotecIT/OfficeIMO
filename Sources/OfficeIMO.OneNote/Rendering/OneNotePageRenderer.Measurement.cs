using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote;

internal static partial class OneNotePageRenderer {
    private sealed partial class RenderContext {
        private int _listMeasurementDepth;

        internal void MeasureWithTemporaryListNumbering(Action measure) {
            ArgumentNullException.ThrowIfNull(measure);
            MeasureWithTemporaryListNumbering(() => {
                measure();
                return true;
            });
        }

        internal double MeasureElementHeight(OneNoteElement element, double width) =>
            MeasureWithTemporaryListNumbering(() => MeasureElementHeightCore(element, width));

        private double MeasureElementHeightCore(OneNoteElement element, double width) {
            if (element is OneNoteImage image) {
                if (!_options.Includes(OneNotePageContent.Images)) return 0D;
                if (TryIdentifyImage(image, out OfficeImageInfo? info)) {
                    double renderWidth = ResolveImageWidth(image, info, width);
                    return Math.Max(1D, ResolveImageHeight(image, info, renderWidth));
                }
                return ResolveImageHeight(image, null, width);
            }
            if (element.Layout?.HeightHalfInches.HasValue == true) {
                AdvanceListNumberingForElement(element);
                return Math.Max(1D, element.Layout.HeightHalfInches.Value * PointsPerHalfInch);
            }
            if (element is OneNoteParagraph paragraph) return MeasureParagraphHeight(paragraph, width);
            if (element is OneNoteOutline outline) {
                ResetListNumbering();
                return MeasureElementsBounds(outline.Children, width).Bottom;
            }
            if (element is OneNoteTable table) return MeasureTableHeight(table, width);
            if (element is OneNoteInk ink) {
                OfficeInkBounds bounds = ink.Ink.GetBounds();
                if (bounds.IsEmpty) return DefaultParagraphHeight;
                double sourceWidth = Math.Max(0.000001D, (bounds.X + bounds.Width) * PointsPerHalfInch);
                double fit = Math.Min(1D, Math.Max(1D, width) / sourceWidth);
                return Math.Max(DefaultParagraphHeight, (bounds.Y + bounds.Height) * PointsPerHalfInch * fit);
            }
            if (element is OneNoteMath math) {
                OfficeMathLayoutMetrics metrics = OfficeMathRenderer.Measure(math.GetExpression(), _options.Math);
                return Math.Max(DefaultParagraphHeight, metrics.Height);
            }
            if (element is OneNoteBinaryElement) return 34D;
            return 32D;
        }

        internal double MeasureElementsHeight(IEnumerable<OneNoteElement> elements, double width) =>
            MeasureElementsBounds(elements, width).Bottom;

        internal (double Right, double Bottom) MeasureElementsBounds(IEnumerable<OneNoteElement> elements, double width) =>
            MeasureWithTemporaryListNumbering(() => MeasureElementsBoundsCore(elements, width));

        private (double Right, double Bottom) MeasureElementsBoundsCore(IEnumerable<OneNoteElement> elements, double width) {
            double right = 0D;
            double bottom = 0D;
            double cursor = 0D;
            double pendingSpace = 0D;
            foreach (OneNoteElement element in elements) {
                bool participatesInFlow = element.Layout?.YHalfInches.HasValue != true;
                double elementX = ElementX(element);
                double elementY = element.Layout?.YHalfInches.HasValue == true
                    ? element.Layout.YHalfInches.Value * PointsPerHalfInch
                    : cursor + Math.Max(pendingSpace, ParagraphSpaceBefore(element));
                double elementWidth = ResolveElementWidth(element, elementX, width);
                double elementHeight = MeasureElementHeight(element, elementWidth);
                double extentWidth = MeasureElementWidthExtent(element, elementWidth);
                right = Math.Max(right, elementX + extentWidth);
                bottom = Math.Max(bottom, elementY + elementHeight);
                if (participatesInFlow) {
                    cursor = Math.Max(cursor, elementY + elementHeight);
                    pendingSpace = element is OneNoteParagraph ? ParagraphSpaceAfter(element) : 6D;
                }
            }
            return (Math.Max(1D, right), Math.Max(DefaultParagraphHeight, Math.Max(bottom, cursor + pendingSpace)));
        }

        internal double MeasureElementWidthExtent(OneNoteElement element, double width) {
            if (element is OneNoteOutline outline) return Math.Max(width, MeasureElementsRight(outline.Children, width));
            if (element is OneNoteParagraph paragraph) return Math.Max(width, MeasureElementsRight(paragraph.Children, width));
            return width;
        }

        // The right edge needs no heights, so nested content is not laid out again for it at every level.
        private double MeasureElementsRight(IEnumerable<OneNoteElement> elements, double width) {
            double right = 1D;
            foreach (OneNoteElement element in elements) {
                double elementX = ElementX(element);
                right = Math.Max(right, elementX + MeasureElementWidthExtent(element, ResolveElementWidth(element, elementX, width)));
            }
            return right;
        }

        private static double ElementX(OneNoteElement element) =>
            element.Layout?.XHalfInches.HasValue == true ? element.Layout.XHalfInches.Value * PointsPerHalfInch : 0D;

        private double ResolveElementWidth(OneNoteElement element, double elementX, double width) =>
            ResolveEstimatedWidth(element, Math.Max(1D, width - Math.Max(0D, elementX)), _options);

        private double MeasureParagraphHeight(OneNoteParagraph paragraph, double width) {
            string prefix = CreateParagraphPrefix(paragraph, advanceListState: true);
            double textHeight;
            if (paragraph.Runs.Count == 0 && prefix.Length == 0) {
                textHeight = DefaultParagraphHeight;
            } else if (paragraph.Runs.Any(run => run.MathExpression != null)) {
                IReadOnlyList<InlineMathLine> lines = CreateInlineMathLines(paragraph, prefix, width);
                double exactLineHeight = ParagraphDistance(paragraph.Style.ExactLineSpacingHalfInches);
                double height = lines.Sum(line => Math.Max(line.Height + 3D, exactLineHeight)) - 3D;
                textHeight = Math.Max(DefaultParagraphHeight, height);
            } else {
                IReadOnlyList<OfficeRichTextRun> runs = CreateParagraphRichTextRuns(paragraph, prefix);
                double fontSize = paragraph.Runs.Count == 0
                    ? _options.DefaultFont.Size
                    : paragraph.Runs.Max(run => run.Style.FontSizePoints ?? _options.DefaultFont.Size);
                double lineHeight = ResolveParagraphLineHeight(paragraph, fontSize);
                textHeight = MeasureRichTextHeight(runs, width, lineHeight, CreateParagraphIndent(paragraph));
            }
            double cursor = textHeight;
            double bottom = textHeight;
            double pendingSpace = 0D;
            foreach (OneNoteElement child in paragraph.Children) {
                bool participatesInFlow = child.Layout?.YHalfInches.HasValue != true;
                double childX = child.Layout?.XHalfInches.HasValue == true ? child.Layout.XHalfInches.Value * PointsPerHalfInch : 0D;
                double childY = child.Layout?.YHalfInches.HasValue == true
                    ? child.Layout.YHalfInches.Value * PointsPerHalfInch
                    : cursor + Math.Max(pendingSpace, ParagraphSpaceBefore(child));
                double childWidth = ResolveEstimatedWidth(
                    child,
                    Math.Max(1D, width - Math.Max(0D, childX)),
                    _options);
                double childHeight = MeasureElementHeight(child, childWidth);
                bottom = Math.Max(bottom, childY + childHeight);
                if (participatesInFlow) {
                    cursor = Math.Max(cursor, childY + childHeight);
                    pendingSpace = child is OneNoteParagraph ? ParagraphSpaceAfter(child) : 5D;
                }
            }
            return Math.Max(DefaultParagraphHeight, Math.Max(bottom, cursor + pendingSpace));
        }

        private double MeasureTableHeight(OneNoteTable table, double width) {
            int columns = Math.Max(table.ColumnWidthsHalfInches.Count, table.Rows.Count == 0 ? 0 : table.Rows.Max(row => row.Cells.Count));
            if (columns == 0) return DefaultParagraphHeight;
            double[] columnWidths = ResolveTableColumns(table, columns, width);
            double height = 0D;
            foreach (OneNoteTableRow row in table.Rows) {
                double rowHeight = 32D;
                for (int column = 0; column < row.Cells.Count && column < columnWidths.Length; column++) {
                    rowHeight = Math.Max(rowHeight,
                        MeasureElementsHeight(row.Cells[column].Content, Math.Max(1D, columnWidths[column] - 8D)) + 8D);
                }
                height += rowHeight;
            }
            return Math.Max(DefaultParagraphHeight, height);
        }

        private T MeasureWithTemporaryListNumbering<T>(Func<T> measure) {
            bool ownsSnapshot = _listMeasurementDepth == 0;
            Dictionary<string, int>? snapshot = ownsSnapshot ? SnapshotListNumbering() : null;
            _listMeasurementDepth++;
            try {
                return measure();
            } finally {
                _listMeasurementDepth--;
                if (ownsSnapshot) RestoreListNumbering(snapshot!);
            }
        }
    }
}
