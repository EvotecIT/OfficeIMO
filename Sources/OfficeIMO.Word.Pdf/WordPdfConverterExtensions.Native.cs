using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private const double NativeDefaultParagraphLineHeight = 1.15D;
        private const double NativeDefaultParagraphSpacingAfter = 0D;
        private const double NativeCalibriSingleLineHeight = 1.220703125D;
        private const double NativeTablePageContinuationSpacingBefore = 24D;
        private const double NativeHeaderFooterFontSize = 9D;
        private const double NativeHeaderFooterLineHeight = NativeHeaderFooterFontSize * 1.2D;
        private const double NativeHeaderFooterBodyGap = 2D;
        private const double NativeMinimumBodyHeight = 72D;
        private const double NativeHeaderFooterDefaultOffset = 18D;
        private const double NativeFooterDefaultOffset = 20D;
        // Header and footer offset of new PDF settings; a different value is the caller's own.
        private const double PdfDefaultRunningOffset = 18D;

        // OOXML auto line spacing is expressed in 240ths of Word's single-line
        // box. Resolve that box from the effective font instead of applying the
        // Calibri/Carlito metric to Arial, Times, or arbitrary embedded faces.
        private static double ResolveNativeWordSingleLineHeight(params string?[] familyCandidates) =>
            ResolveNativeWordSingleLineHeight(null, familyCandidates);

        private static double ResolveNativeWordSingleLineHeight(
            NativeFontMap? nativeFontMap,
            params string?[] familyCandidates) =>
            ResolveNativeWordSingleLineHeight(nativeFontMap, bold: false, italic: false, familyCandidates);

        private static double ResolveNativeWordSingleLineHeight(
            NativeFontMap? nativeFontMap,
            bool bold,
            bool italic,
            string?[] familyCandidates,
            bool complexScript = false) {
            foreach (string? candidate in familyCandidates) {
                if (string.IsNullOrWhiteSpace(candidate)) {
                    continue;
                }

                if (nativeFontMap?.TryResolveLineSpacingRatio(candidate, bold, italic, complexScript, out double resolvedRatio) == true) {
                    return resolvedRatio;
                }

                string normalized = NormalizeNativeFontFamily(candidate!);
                if (normalized.StartsWith("calibri", StringComparison.OrdinalIgnoreCase) ||
                    normalized.StartsWith("carlito", StringComparison.OrdinalIgnoreCase)) {
                    return NativeCalibriSingleLineHeight;
                }
            }

            if (nativeFontMap?.TryResolveDefaultLineSpacingRatio(out double defaultRatio) == true) {
                return defaultRatio;
            }

            return NativeDefaultParagraphLineHeight;
        }

        private interface INativePdfFlow {
            void ContinuedFlow(Action<PdfCore.PdfContentBuilder> build, Action<PdfCore.PdfContentBuilder>? separator,
                Action<PdfCore.PdfContentBuilder>? continuationSeparator, Action<PdfCore.PdfContentBuilder>? continuationNotice,
                bool reserveFinalNotice, bool allowContinuationSeparatorInBottomMargin);
            PdfCore.PdfFootnoteDefinition DefineFootnote(Action<PdfCore.PdfContentBuilder> build, PdfCore.PdfFootnoteOptions options);
            bool SupportsPositionedTables { get; }
            global::OfficeIMO.OfficePageSize PageSize { get; }
            void PageBreak(bool preserveEmptyPage = false, PdfCore.PdfPageBreakMark mark = default);
            void ColumnBreak();
            void Spacer(double height, bool leadsLine = false);
            void EmptyLine(double height, double fitHeight, bool suppressLineNumber, (string Name, double SpacingAfter)? layoutAnchor = null);
            void ParagraphSpacingBefore(double height);
            void ParagraphSpacingAfter(double height);
            void Bookmark(string name);
            void LayoutAnchor(string anchor);
            void TableOfContents(PdfCore.PdfTableOfContentsOptions options);
            void HR(double? thickness = null, global::OfficeIMO.OfficeColor? color = null, double? spacingBefore = null, double? spacingAfter = null, PdfCore.PdfHorizontalRuleStyle? style = null);
            void Paragraph(Action<PdfCore.PdfParagraph> build, global::OfficeIMO.OfficeAlignment align = global::OfficeIMO.OfficeAlignment.Left, global::OfficeIMO.OfficeColor? defaultColor = null, PdfCore.PdfParagraphStyle? style = null);
            void Panel(Action<PdfCore.PdfContentBuilder> build, PdfCore.PdfPanelStyle? style = null);
            void PanelParagraph(Action<PdfCore.PdfParagraph> build, PdfCore.PdfPanelStyle? style = null, global::OfficeIMO.OfficeAlignment align = global::OfficeIMO.OfficeAlignment.Left, global::OfficeIMO.OfficeColor? defaultColor = null, PdfCore.PdfParagraphStyle? paragraphStyle = null);
            void Heading(int level, string text, Action<PdfCore.PdfParagraph> build, global::OfficeIMO.OfficeAlignment align, global::OfficeIMO.OfficeColor? color, PdfCore.PdfHeadingStyle? style);
            void RichNumbered(IEnumerable<PdfCore.PdfListItem> items, global::OfficeIMO.OfficeAlignment align, global::OfficeIMO.OfficeColor? color, int startNumber, PdfCore.PdfListStyle? style);
            void RichBullets(IEnumerable<PdfCore.PdfListItem> items, global::OfficeIMO.OfficeAlignment align, global::OfficeIMO.OfficeColor? color, PdfCore.PdfListStyle? style);
            void TextField(string name, double width, double height, string value, global::OfficeIMO.OfficeAlignment align, double fontSize, double spacingBefore, double spacingAfter, PdfCore.PdfFormFieldStyle? style = null);
            void ChoiceField(string name, IEnumerable<string> options, string? value, double width, double height, global::OfficeIMO.OfficeAlignment align, double fontSize, double spacingBefore, double spacingAfter, bool isComboBox, PdfCore.PdfFormFieldStyle? style = null);
            void CheckBox(string name, bool isChecked, double size, global::OfficeIMO.OfficeAlignment align, double spacingBefore, double spacingAfter, string checkedValueName = "Yes", PdfCore.PdfFormFieldStyle? style = null);
            void Shape(OfficeShape shape, global::OfficeIMO.OfficeAlignment? align = null, double? spacingBefore = null, double? spacingAfter = null, PdfCore.PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null);
            void Drawing(OfficeDrawing drawing, global::OfficeIMO.OfficeAlignment? align = null, double? spacingBefore = null, double? spacingAfter = null, PdfCore.PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null);
            void Canvas(Action<PdfCore.PdfPageCanvas> build);
            IReadOnlyList<PdfCore.IPdfBlock> CaptureBlocks(Action<PdfCore.PdfContentBuilder> build);
            void Table(IEnumerable<PdfCore.PdfTableCell[]> rows, global::OfficeIMO.OfficeAlignment align, PdfCore.PdfTableStyle? style);
            void Image(byte[] bytes, double width, double height, global::OfficeIMO.OfficeAlignment? align = null, PdfCore.PdfImageStyle? style = null, string? linkUri = null, string? linkContents = null);
        }

        private sealed class NativePdfDocumentFlow : INativePdfFlow {
            public void ContinuedFlow(Action<PdfCore.PdfContentBuilder> build, Action<PdfCore.PdfContentBuilder>? separator,
                Action<PdfCore.PdfContentBuilder>? continuationSeparator, Action<PdfCore.PdfContentBuilder>? continuationNotice,
                bool reserveFinalNotice, bool allowContinuationSeparatorInBottomMargin) =>
                _pdf.ContinuedFlow(build, separator, continuationSeparator, continuationNotice, reserveFinalNotice,
                    allowContinuationSeparatorInBottomMargin);
            public PdfCore.PdfFootnoteDefinition DefineFootnote(Action<PdfCore.PdfContentBuilder> build, PdfCore.PdfFootnoteOptions options) => _pdf.DefineFootnote(build, options);
            public bool SupportsPositionedTables => true;
            private readonly PdfCore.PdfDocument _pdf;

            public NativePdfDocumentFlow(PdfCore.PdfDocument pdf, global::OfficeIMO.OfficePageSize pageSize) {
                _pdf = pdf;
                PageSize = pageSize;
            }

            public global::OfficeIMO.OfficePageSize PageSize { get; }

            public void PageBreak(bool preserveEmptyPage = false, PdfCore.PdfPageBreakMark mark = default) => _pdf.PageBreak(preserveEmptyPage, mark);
            public void ColumnBreak() => _pdf.PageBreak(preserveEmptyPage: true);
            public void Spacer(double height, bool leadsLine = false) => _pdf.Spacer(height, leadsLine: leadsLine);
            public void EmptyLine(double height, double fitHeight, bool suppressLineNumber, (string Name, double SpacingAfter)? layoutAnchor = null) => _pdf.EmptyLine(height, suppressLineNumber, fitHeight, layoutAnchor);
            public void ParagraphSpacingBefore(double height) { if (height > 0D) _pdf.SpaceBeforeParagraph(height); }
            // Word never carries a paragraph's space after onto the next page.
            public void ParagraphSpacingAfter(double height) { if (height > 0D) _pdf.Spacer(height, clipsAtFrameEnd: true); }
            public void Bookmark(string name) => _pdf.Bookmark(name);
            public void LayoutAnchor(string anchor) => _pdf.LayoutAnchor(anchor);
            public void TableOfContents(PdfCore.PdfTableOfContentsOptions options) => _pdf.TableOfContents(options);
            public void HR(double? thickness = null, global::OfficeIMO.OfficeColor? color = null, double? spacingBefore = null, double? spacingAfter = null, PdfCore.PdfHorizontalRuleStyle? style = null) => _pdf.HR(thickness, color, spacingBefore, spacingAfter, style);
            public void Paragraph(Action<PdfCore.PdfParagraph> build, global::OfficeIMO.OfficeAlignment align = global::OfficeIMO.OfficeAlignment.Left, global::OfficeIMO.OfficeColor? defaultColor = null, PdfCore.PdfParagraphStyle? style = null) => _pdf.Paragraph(build, align, defaultColor, style);
            public void Panel(Action<PdfCore.PdfContentBuilder> build, PdfCore.PdfPanelStyle? style = null) => _pdf.Panel(build, style);
            public void PanelParagraph(Action<PdfCore.PdfParagraph> build, PdfCore.PdfPanelStyle? style = null, global::OfficeIMO.OfficeAlignment align = global::OfficeIMO.OfficeAlignment.Left, global::OfficeIMO.OfficeColor? defaultColor = null, PdfCore.PdfParagraphStyle? paragraphStyle = null) =>
                _pdf.Panel(content => content.Paragraph(build, align, defaultColor, CreateNativePanelParagraphStyle(paragraphStyle, style)), style);
            public void Heading(int level, string text, Action<PdfCore.PdfParagraph> build, global::OfficeIMO.OfficeAlignment align, global::OfficeIMO.OfficeColor? color, PdfCore.PdfHeadingStyle? style) {
                _pdf.Heading(level, text, build, align, color, style);
            }
            public void RichNumbered(IEnumerable<PdfCore.PdfListItem> items, global::OfficeIMO.OfficeAlignment align, global::OfficeIMO.OfficeColor? color, int startNumber, PdfCore.PdfListStyle? style) => _pdf.RichNumbered(items, align, color, startNumber, style);
            public void RichBullets(IEnumerable<PdfCore.PdfListItem> items, global::OfficeIMO.OfficeAlignment align, global::OfficeIMO.OfficeColor? color, PdfCore.PdfListStyle? style) => _pdf.RichBullets(items, align, color, style);
            public void TextField(string name, double width, double height, string value, global::OfficeIMO.OfficeAlignment align, double fontSize, double spacingBefore, double spacingAfter, PdfCore.PdfFormFieldStyle? style) => _pdf.TextField(name, global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), value, align, global::OfficeIMO.OfficeLength.Points(fontSize), global::OfficeIMO.OfficeLength.Points(spacingBefore), global::OfficeIMO.OfficeLength.Points(spacingAfter), style);
            public void ChoiceField(string name, IEnumerable<string> options, string? value, double width, double height, global::OfficeIMO.OfficeAlignment align, double fontSize, double spacingBefore, double spacingAfter, bool isComboBox, PdfCore.PdfFormFieldStyle? style) => _pdf.ChoiceField(name, options, value, width, height, align, fontSize, spacingBefore, spacingAfter, isComboBox, style);
            public void CheckBox(string name, bool isChecked, double size, global::OfficeIMO.OfficeAlignment align, double spacingBefore, double spacingAfter, string checkedValueName, PdfCore.PdfFormFieldStyle? style) => _pdf.CheckBox(name, isChecked, size, align, spacingBefore, spacingAfter, checkedValueName, style);
            public void Shape(OfficeShape shape, global::OfficeIMO.OfficeAlignment? align = null, double? spacingBefore = null, double? spacingAfter = null, PdfCore.PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) => _pdf.Shape(shape, align, spacingBefore, spacingAfter, style, linkUri, linkContents);
            public void Drawing(OfficeDrawing drawing, global::OfficeIMO.OfficeAlignment? align = null, double? spacingBefore = null, double? spacingAfter = null, PdfCore.PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) => _pdf.Drawing(drawing, align, spacingBefore, spacingAfter, style, linkUri, linkContents);
            public void Canvas(Action<PdfCore.PdfPageCanvas> build) => _pdf.Canvas(build);
            public IReadOnlyList<PdfCore.IPdfBlock> CaptureBlocks(Action<PdfCore.PdfContentBuilder> build) => _pdf.BuildFlowBlocks(build);
            public void Table(IEnumerable<PdfCore.PdfTableCell[]> rows, global::OfficeIMO.OfficeAlignment align, PdfCore.PdfTableStyle? style) => _pdf.Table(rows, align, style);
            public void Image(byte[] bytes, double width, double height, global::OfficeIMO.OfficeAlignment? align = null, PdfCore.PdfImageStyle? style = null, string? linkUri = null, string? linkContents = null) => _pdf.Image(bytes, width, height, align, style: style ?? CreateNativeImageStyle(), linkUri: linkUri, linkContents: linkContents);
        }

        private sealed class NativePdfColumnFlow : INativePdfFlow {
            public void ContinuedFlow(Action<PdfCore.PdfContentBuilder> build, Action<PdfCore.PdfContentBuilder>? separator,
                Action<PdfCore.PdfContentBuilder>? continuationSeparator, Action<PdfCore.PdfContentBuilder>? continuationNotice,
                bool reserveFinalNotice, bool allowContinuationSeparatorInBottomMargin) =>
                _column.ContinuedFlow(build, separator, continuationSeparator, continuationNotice, reserveFinalNotice,
                    allowContinuationSeparatorInBottomMargin);
            public PdfCore.PdfFootnoteDefinition DefineFootnote(Action<PdfCore.PdfContentBuilder> build, PdfCore.PdfFootnoteOptions options) => _column.DefineFootnote(build, options);
            public bool SupportsPositionedTables { get; init; }
            private readonly PdfCore.PdfPageBuilder? _page;
            private readonly PdfCore.PdfContentBuilder _column;

            public NativePdfColumnFlow(PdfCore.PdfPageBuilder page, PdfCore.PdfContentBuilder column, global::OfficeIMO.OfficePageSize pageSize) {
                _page = page;
                _column = column;
                PageSize = pageSize;
            }

            internal NativePdfColumnFlow(PdfCore.PdfContentBuilder content, global::OfficeIMO.OfficePageSize pageSize) {
                _column = content;
                PageSize = pageSize;
            }

            public global::OfficeIMO.OfficePageSize PageSize { get; }

            public void PageBreak(bool preserveEmptyPage = false, PdfCore.PdfPageBreakMark mark = default) => _column.PageBreak(preserveEmptyPage, mark);
            public void ColumnBreak() => _column.ColumnBreak();
            public void Spacer(double height, bool leadsLine = false) => _column.Spacer(height, leadsLine);
            public void EmptyLine(double height, double fitHeight, bool suppressLineNumber, (string Name, double SpacingAfter)? layoutAnchor = null) => _column.EmptyLine(height, suppressLineNumber, fitHeight, layoutAnchor);
            public void ParagraphSpacingBefore(double height) { if (height > 0D) _column.SpaceBeforeParagraph(height); }
            public void ParagraphSpacingAfter(double height) { if (height > 0D) _column.SpaceAfterParagraph(height); }
            public void Bookmark(string name) => _column.Bookmark(name);
            public void LayoutAnchor(string anchor) => _column.LayoutAnchor(anchor);
            public void TableOfContents(PdfCore.PdfTableOfContentsOptions options) => _column.TableOfContents(options);
            public void HR(double? thickness = null, global::OfficeIMO.OfficeColor? color = null, double? spacingBefore = null, double? spacingAfter = null, PdfCore.PdfHorizontalRuleStyle? style = null) => _column.HorizontalRule(((double?)(thickness) is double physicalLength4 ? global::OfficeIMO.OfficeLength.Points(physicalLength4) : (global::OfficeIMO.OfficeLength?)null), color, ((double?)(spacingBefore) is double physicalLength5 ? global::OfficeIMO.OfficeLength.Points(physicalLength5) : (global::OfficeIMO.OfficeLength?)null), ((double?)(spacingAfter) is double physicalLength6 ? global::OfficeIMO.OfficeLength.Points(physicalLength6) : (global::OfficeIMO.OfficeLength?)null), style);
            public void Paragraph(Action<PdfCore.PdfParagraph> build, global::OfficeIMO.OfficeAlignment align = global::OfficeIMO.OfficeAlignment.Left, global::OfficeIMO.OfficeColor? defaultColor = null, PdfCore.PdfParagraphStyle? style = null) => _column.Paragraph(build, align, defaultColor, style);
            public void Panel(Action<PdfCore.PdfContentBuilder> build, PdfCore.PdfPanelStyle? style = null) => _column.Panel(build, style);
            public void PanelParagraph(Action<PdfCore.PdfParagraph> build, PdfCore.PdfPanelStyle? style = null, global::OfficeIMO.OfficeAlignment align = global::OfficeIMO.OfficeAlignment.Left, global::OfficeIMO.OfficeColor? defaultColor = null, PdfCore.PdfParagraphStyle? paragraphStyle = null) =>
                _column.Panel(content => content.Paragraph(build, align, defaultColor, CreateNativePanelParagraphStyle(paragraphStyle, style)), style);
            public void Heading(int level, string text, Action<PdfCore.PdfParagraph> build, global::OfficeIMO.OfficeAlignment align, global::OfficeIMO.OfficeColor? color, PdfCore.PdfHeadingStyle? style) {
                _column.Heading(level, text, build, align, color, style);
            }
            public void RichNumbered(IEnumerable<PdfCore.PdfListItem> items, global::OfficeIMO.OfficeAlignment align, global::OfficeIMO.OfficeColor? color, int startNumber, PdfCore.PdfListStyle? style) => _column.NumberedList(items, align, color, startNumber, style);
            public void RichBullets(IEnumerable<PdfCore.PdfListItem> items, global::OfficeIMO.OfficeAlignment align, global::OfficeIMO.OfficeColor? color, PdfCore.PdfListStyle? style) => _column.List(items, align, color, style);
            public void TextField(string name, double width, double height, string value, global::OfficeIMO.OfficeAlignment align, double fontSize, double spacingBefore, double spacingAfter, PdfCore.PdfFormFieldStyle? style) => _column.TextField(name, global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), value, align, global::OfficeIMO.OfficeLength.Points(fontSize), global::OfficeIMO.OfficeLength.Points(spacingBefore), global::OfficeIMO.OfficeLength.Points(spacingAfter), style);
            public void ChoiceField(string name, IEnumerable<string> options, string? value, double width, double height, global::OfficeIMO.OfficeAlignment align, double fontSize, double spacingBefore, double spacingAfter, bool isComboBox, PdfCore.PdfFormFieldStyle? style) => _column.ChoiceField(name, options, value, global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), align, global::OfficeIMO.OfficeLength.Points(fontSize), global::OfficeIMO.OfficeLength.Points(spacingBefore), global::OfficeIMO.OfficeLength.Points(spacingAfter), isComboBox, style);
            public void CheckBox(string name, bool isChecked, double size, global::OfficeIMO.OfficeAlignment align, double spacingBefore, double spacingAfter, string checkedValueName, PdfCore.PdfFormFieldStyle? style) => _column.CheckBox(name, isChecked, global::OfficeIMO.OfficeLength.Points(size), align, global::OfficeIMO.OfficeLength.Points(spacingBefore), global::OfficeIMO.OfficeLength.Points(spacingAfter), checkedValueName, style);
            public void Shape(OfficeShape shape, global::OfficeIMO.OfficeAlignment? align = null, double? spacingBefore = null, double? spacingAfter = null, PdfCore.PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) => _column.Shape(shape, align, ((double?)(spacingBefore) is double physicalLength15 ? global::OfficeIMO.OfficeLength.Points(physicalLength15) : (global::OfficeIMO.OfficeLength?)null), ((double?)(spacingAfter) is double physicalLength16 ? global::OfficeIMO.OfficeLength.Points(physicalLength16) : (global::OfficeIMO.OfficeLength?)null), style, linkUri, linkContents);
            public void Drawing(OfficeDrawing drawing, global::OfficeIMO.OfficeAlignment? align = null, double? spacingBefore = null, double? spacingAfter = null, PdfCore.PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) => _column.Drawing(drawing, align, ((double?)(spacingBefore) is double physicalLength17 ? global::OfficeIMO.OfficeLength.Points(physicalLength17) : (global::OfficeIMO.OfficeLength?)null), ((double?)(spacingAfter) is double physicalLength18 ? global::OfficeIMO.OfficeLength.Points(physicalLength18) : (global::OfficeIMO.OfficeLength?)null), style, linkUri, linkContents);
            public IReadOnlyList<PdfCore.IPdfBlock> CaptureBlocks(Action<PdfCore.PdfContentBuilder> build) => _column.CaptureBlocks(build);
            public void Canvas(Action<PdfCore.PdfPageCanvas> build) {
                if (_page == null) _column.Canvas(build);
                else _page.Canvas(build);
            }
            public void Table(IEnumerable<PdfCore.PdfTableCell[]> rows, global::OfficeIMO.OfficeAlignment align, PdfCore.PdfTableStyle? style) => _column.Table(rows, new PdfCore.PdfTableOptions { Alignment = align, Style = style });
            public void Image(byte[] bytes, double width, double height, global::OfficeIMO.OfficeAlignment? align = null, PdfCore.PdfImageStyle? style = null, string? linkUri = null, string? linkContents = null) {
                PdfCore.PdfImageStyle effective = style ?? CreateNativeImageStyle();
                if (align.HasValue) {
                    effective = effective.Clone();
                    effective.Alignment = align.Value;
                }
                _column.Image(bytes, global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), effective, linkUri, linkContents);
            }
        }

        /// <summary>Preserves text layout inside decorations while the surrounding panel owns paragraph spacing.</summary>
        private static PdfCore.PdfParagraphStyle? CreateNativePanelParagraphStyle(PdfCore.PdfParagraphStyle? style, PdfCore.PdfPanelStyle? panelStyle) {
            if (style == null) return null;
            PdfCore.PdfParagraphStyle result = style.Clone();
            result.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
            result.SpacingAfter = global::OfficeIMO.OfficeLength.Points(panelStyle == null ? 0D : Math.Max(0D, ((style.SpacingAfter?.ToPoints()) ?? 0D) - panelStyle.SpacingAfter.ToPoints()));
            return result;
        }

        private static PdfCore.PdfDocument CreateOfficeIMOPdfDocument(WordDocument document, WordPdfExportOptions? options) {
            CancellationToken cancellationToken = options?.CancellationToken ?? CancellationToken.None;
            cancellationToken.ThrowIfCancellationRequested();
            ResetNativeStyleLookupCache(document, options);
            OfficeDocumentProperties properties = document.Properties;
            var nativeFontMap = new NativeFontMap(options?.Report, document);
            Dictionary<WordParagraph, WordDocumentTraversal.ResolvedListMarker> resolvedMarkers =
                WordDocumentTraversal.BuildResolvedListMarkers(document, cancellationToken);
            using IDisposable listInfoScope = WordDocumentTraversal.UseResolvedListMarkers(document, resolvedMarkers);
            CurrentNativeStyleReferences?.CompleteNavigation(document, resolvedMarkers, options);
            Dictionary<WordParagraph, (int Level, string Marker)> listMarkers = resolvedMarkers.ToDictionary(
                pair => pair.Key, pair => (pair.Value.Level, pair.Value.Marker), resolvedMarkers.Comparer);
            if (options != null) {
                IEnumerable<WordDocumentTraversal.ResolvedListMarker> renderedMarkers = resolvedMarkers
                    .Where(pair => IsNativeRenderedListStoryParagraph(document, pair.Key))
                    .Select(pair => pair.Value);
                foreach (int pictureBulletId in WordDocumentTraversal.GetPictureBulletFallbackIds(renderedMarkers)) {
                    AddNativeExportWarning(options, "native-picture-bullet-text-fallback", "list marker",
                        "Picture bullet " + pictureBulletId.ToString(CultureInfo.InvariantCulture) + " is represented by a portable text bullet in PDF output.");
                }
            }
            PdfCore.PdfDocument pdf = PdfCore.PdfDocument.CreateForImportedLayout(CreateNativeOptions(
                    document,
                    options,
                    nativeFontMap,
                    listMarkers));
            pdf.UpdateProperties(new PdfCore.PdfDocumentProperties {
                Title = options?.PdfOptions.Properties.Title ?? properties.Title,
                Author = options?.PdfOptions.Properties.Author ?? properties.Author,
                Subject = options?.PdfOptions.Properties.Subject ?? properties.Subject,
                Keywords = BuildNativeKeywords(options, properties)
            });

            Dictionary<WordParagraph, (int Level, int Index)> listIndices = WordDocumentTraversal.BuildListIndices(document);
            Dictionary<OfficeXmlNode, string> headingDestinations = BuildNativeHeadingDestinations(document);
            IReadOnlyDictionary<OfficeXmlNode, IReadOnlyList<NativeTableOfContentsEntry>> tableOfContentsEntries =
                CurrentNativeStyleReferences?.GetContentsEntries(document, resolvedMarkers, headingDestinations) ?? NativeTableOfContentsEntry.None;
            NativeDocumentDefaults nativeDefaults = GetNativeDocumentDefaults(document, nativeFontMap);
            nativeDefaults = nativeDefaults with {
                RunningTextBoxStoryPeers = GetNativeRunningTextBoxStoryPeers(document, options)
            };
            PrepareNativeReviewMarkupBalloons(nativeDefaults, nativeFontMap);
            var footnoteNumbersById = new NativeNoteNumbering(document, options);
            nativeDefaults = nativeDefaults with { NoteNumbering = footnoteNumbersById };
            nativeDefaults = nativeDefaults with {
                BookmarkTargets = CreateNativeBookmarkTargets(document, options, nativeDefaults, nativeFontMap, footnoteNumbersById)
            };
            IReadOnlyList<WordSection> sections = document.Sections;
            bool[]? continuesNarrower = null;
            bool canContinueRunningStories = SupportsNativeContinuousRunningStoryDocument(document, sections);
            string? pageFootnoteBodyProfileGap = null;
            bool pageFootnoteBodyProfileChecked = false;
            var documentEndnotes = new List<PdfFootnote>();
            double? previousSectionSpacingAfter = null;
            for (int sectionIndex = 0; sectionIndex < sections.Count;) {
                cancellationToken.ThrowIfCancellationRequested();
                int sectionGroupEnd = GetNativePdfSectionGroupEnd(sections, sectionIndex, options, listMarkers, canContinueRunningStories);
                bool changesRunningStories = NativeSectionGroupChangesRunningStories(sections, sectionIndex, sectionGroupEnd);
                WordSection firstSection = sections[sectionIndex];
                bool preserveLogicalRunningSections = changesRunningStories || UsesNativeSectionPageCounts(firstSection) || firstSection.PageSetup.DifferentFirstPage;
                global::OfficeIMO.OfficePageSize sectionPageSize = GetNativePageSize(firstSection, options);
                (double Header, double Footer) headerFooterMarginExpansion = GetNativeHeaderFooterMarginExpansion(firstSection, options, listMarkers);
                global::OfficeIMO.OfficeInsets sectionMargins = GetNativeMargins(firstSection, options, headerFooterMarginExpansion);
                double sectionContentWidth = Math.Max(1D, sectionPageSize.Width.ToPoints() - sectionMargins.Left.ToPoints() - sectionMargins.Right.ToPoints());
                pdf.Page(page => {
                    page.Size(sectionPageSize);
                    page.Margin(sectionMargins);
                    page.MirrorMargins(ShouldMirrorNativeMargins(firstSection, options));
                    page.StartOnPageParity(GetNativeSectionStartParity(firstSection), useContinuingPageNumber: true);
                    // A continuous section stays on the current page whenever the paper size allows,
                    // even when it changes margins, numbering or running stories.
                    page.ContinueOnCurrentPage(sectionIndex > 0 && firstSection.BreakType == WordSectionBreakType.Continuous);
                    page.AlignContentVertically(firstSection.VerticalAlignment);
                    ConfigureNativePageBorders(page, firstSection);
                    ConfigureNativeLineNumbers(page, firstSection, nativeDefaults, nativeFontMap);
                    ConfigureNativePageNumbering(page, firstSection);
                    ConfigureNativeHeaderFooter(page, firstSection, options, headerFooterMarginExpansion.Header, headerFooterMarginExpansion.Footer, nativeFontMap, listMarkers);
                    ConfigureNativeRunningHeaderFooter(page, firstSection, options, nativeFontMap, listMarkers, nativeDefaults);
                    var collapseFlow = new NativeSpacingCollapseFlow(new NativePdfDocumentFlow(pdf, sectionPageSize), nativeDefaults);
                    // Every section group starts a fresh PDF section, where the top of the frame
                    // would otherwise drop the space before. New-page sections keep it, and so do
                    // continuous sections that cannot share the previous group, whether Word
                    // starts them on a new page (paper size) or continues on the same one.
                    double? incomingSectionSpacingAfter = previousSectionSpacingAfter;
                    collapseFlow.PreserveNextSpacingBefore(incomingSectionSpacingAfter);
                    previousSectionSpacingAfter = null;
                    INativePdfFlow flow = collapseFlow;

                    for (int currentSectionIndex = sectionIndex; currentSectionIndex < sectionGroupEnd; currentSectionIndex++) {
                        cancellationToken.ThrowIfCancellationRequested();
                        WordSection section = sections[currentSectionIndex];
                        if (preserveLogicalRunningSections) {
                            if (changesRunningStories && currentSectionIndex > sectionIndex) {
                                PdfCore.PdfCreateOptions continuationOptions = CreateNativeContinuousRunningOptions(
                                    pdf, section, options, nativeFontMap, listMarkers, nativeDefaults);
                                pdf.BeginRunningContentSection(currentSectionIndex, continuationOptions);
                            } else pdf.BeginRunningContentSection(currentSectionIndex);
                        }
                        footnoteNumbersById.BeginSection(section);
                        if (options != null) {
                            foreach (string bookmark in options.CarriedBookmarks) flow.Bookmark(bookmark);
                            options.CarriedBookmarks.Clear();
                        }
                        IReadOnlyList<WordElement> elements = CollapseNativeParagraphElements(section.Elements);
                        List<PdfFootnote> footnotes = CollectNativeFootnotes(elements, footnoteNumbersById, documentEndnotes);
                        if (!pageFootnoteBodyProfileChecked && footnotes.Any(note => !note.IsEndnote)) {
                            pageFootnoteBodyProfileGap = GetNativePageFootnoteBodyProfileGap(sections);
                            pageFootnoteBodyProfileChecked = true;
                        }
                        if (TryPrepareNativePageFootnotes(flow, section, elements, footnoteNumbersById, options, nativeDefaults, nativeFontMap,
                            pageFootnoteBodyProfileGap ?? ((continuesNarrower ??= FindNativeSectionsContinuingNarrower(sections, options))[currentSectionIndex]
                                ? "A following continuous section has a smaller usable page width; page-note continuation cannot yet reflow to that width."
                                : null)))
                            footnotes.RemoveAll(note => !note.IsEndnote);
                        else if (footnotes.Any(note => !note.IsEndnote))
                            footnoteNumbersById.ReportPlacementFallback();
                        CollectNativeRunningFootnoteFallback(section, footnotes, footnoteNumbersById, options);
                        if (currentSectionIndex + 1 == sections.Count) footnotes.AddRange(documentEndnotes);

                        if (TryRenderNativeEmptySectionMark(flow, section, elements, nativeDefaults, nativeFontMap, options)) {
                            previousSectionSpacingAfter = collapseFlow.PendingSpacingAfter;
                            RenderNativeSectionEndNotes(collapseFlow, footnotes, section, footnoteNumbersById, options, nativeDefaults, nativeFontMap);
                            continue;
                        }

                        if (TryRenderNativeSectionColumns(
                            page,
                            section,
                            elements,
                            listMarkers,
                            listIndices,
                            footnoteNumbersById,
                            options,
                            tableOfContentsEntries,
                            headingDestinations,
                            nativeDefaults,
                            nativeFontMap,
                            // A following section that only changes borders, alignment or line numbers still ends the columns level.
                            balanceColumns: currentSectionIndex + 1 < sectionGroupEnd || sectionGroupEnd < sections.Count &&
                                !NativeSectionDecorationsEquivalent(section, sections[sectionGroupEnd]) &&
                                CanMergeNativeContinuousSection(section, sections[sectionGroupEnd], options, listMarkers, canContinueRunningStories),
                            // A continuous column section below earlier text starts a fresh column
                            // frame, but Word collapses its first paragraph with the text above.
                            preserveSpacingBefore: true,
                            incomingSpacingAfter: currentSectionIndex > sectionIndex ? collapseFlow.PendingSpacingAfter : incomingSectionSpacingAfter,
                            captureOutgoingSpacingAfter: spacingAfter => previousSectionSpacingAfter = spacingAfter)) {
                            // The column body used the carried spacing; a continuous section that
                            // follows on this page collapses only with the column text's space after.
                            if (currentSectionIndex == sectionIndex) collapseFlow.ClearPreservedSpacingBefore();
                            collapseFlow.RestorePendingSpacingAfter(previousSectionSpacingAfter);
                            RenderNativeSectionEndNotes(collapseFlow, footnotes, section, footnoteNumbersById, options, nativeDefaults, nativeFontMap);
                            continue;
                        }

                        int rejectedJoinUntil = -1;
                        for (int i = 0; i < elements.Count; i++) {
                            cancellationToken.ThrowIfCancellationRequested();
                            WordElement element = elements[i];
                            if (element is WordFootnote) {
                                continue;
                            }

                            if (TryRenderNativeParagraphFrame(flow, elements, ref i,
                                paragraph => listMarkers.TryGetValue(paragraph, out var frameMarker) ? frameMarker : null,
                                footnoteNumbersById, options, sectionContentWidth, nativeDefaults, nativeFontMap, headingDestinations)) continue;

                            if (TryRenderNativeJoinedParagraphs(flow, elements, ref i, ref rejectedJoinUntil,
                                paragraph => listMarkers.TryGetValue(paragraph, out var joinMarker) ? joinMarker : null,
                                footnoteNumbersById, options, nativeDefaults, nativeFontMap)) continue;

                            if (TryRenderNativeList(
                                flow,
                                elements,
                                ref i,
                                listMarkers,
                                listIndices,
                                footnoteNumbersById,
                                nativeDefaults,
                                nativeFontMap,
                                headingDestinations)) {
                                continue;
                            }

                            RenderNativeElement(
                                flow,
                                element,
                                section,
                                paragraph => listMarkers.TryGetValue(paragraph, out var marker) ? marker : null,
                                GetNativeFootnoteNumbersForElement(elements, i, footnoteNumbersById),
                                footnoteNumbersById,
                                options,
                                tableOfContentsEntries,
                                headingDestinations,
                                sectionContentWidth,
                                nativeDefaults,
                                nativeFontMap,
                                nextElement: GetNextNativeRenderableElement(elements, i));
                        }

                        RenderNativeImplicitTerminalBodyBarParagraph(flow, section, options, nativeDefaults, nativeFontMap);
                        // Notes rendered at the end of the section are not body text, so the
                        // boundary is read before them.
                        previousSectionSpacingAfter = GetNativeSectionOutgoingSpacingAfter(section, elements, collapseFlow, nativeDefaults, nativeFontMap);
                        RenderNativeSectionEndNotes(collapseFlow, footnotes, section, footnoteNumbersById, options, nativeDefaults, nativeFontMap);
                    }
                });

                sectionIndex = sectionGroupEnd;
            }

            // The lookup cache is conversion-scoped. Releasing it here preserves the pre-existing
            // post-conversion behavior and prevents disposed document state from being reused.
            // Headers and footers are drawn later.
            ResetNativeStyleLookupCache(document, options);
            cancellationToken.ThrowIfCancellationRequested();
            if (options != null) {
                ReportNativeLinearEquations(document, options, nativeFontMap);
                ReportNativeUnsupportedHyphenation(nativeDefaults.Hyphenation, options);
            }
            return pdf;
        }

        private static bool IsNativeRenderedListStoryParagraph(WordDocument document, WordParagraph paragraph) {
            OfficeXmlNode source = paragraph.Node();
            if (IsNativeDescendantOf(source, document.BodyNode())) {
                return true;
            }

            foreach (WordSection section in document.Sections) {
                if (IsNativeDescendantOf(source, NativeStoryNode(section.ResolveDefaultHeader())) ||
                    IsNativeDescendantOf(source, NativeStoryNode(section.ResolveDefaultFooter()))) {
                    return true;
                }

                if (section.PageSetup.DifferentFirstPage &&
                    (IsNativeDescendantOf(source, NativeStoryNode(section.ResolveFirstHeader())) ||
                     IsNativeDescendantOf(source, NativeStoryNode(section.ResolveFirstFooter())))) {
                    return true;
                }

                if (section.PageSetup.DifferentOddAndEvenPages &&
                    (IsNativeDescendantOf(source, NativeStoryNode(section.ResolveEvenHeader())) ||
                     IsNativeDescendantOf(source, NativeStoryNode(section.ResolveEvenFooter())))) {
                    return true;
                }
            }

            return false;
        }

        private static OfficeXmlNode NativeStoryNode(WordHeaderFooter? story) => story?.Node() ?? default;

        private static bool IsNativeDescendantOf(OfficeXmlNode element, OfficeXmlNode ancestor) {
            if (ancestor.IsNone) {
                return false;
            }

            for (OfficeXmlNode current = element.Parent; !current.IsNone; current = current.Parent) {
                if (current == ancestor) {
                    return true;
                }
            }

            return false;
        }

        private static int GetNativePdfSectionGroupEnd(IReadOnlyList<WordSection> sections, int startIndex, WordPdfExportOptions? options, IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers, bool canContinueRunningStories) {
            int endIndex = startIndex + 1;
            while (endIndex < sections.Count && NativeSectionDecorationsEquivalent(sections[endIndex - 1], sections[endIndex]) &&
                CanMergeNativeContinuousSection(sections[endIndex - 1], sections[endIndex], options, listMarkers, canContinueRunningStories)) {
                endIndex++;
            }

            return endIndex;
        }

        /// <summary>Whether one page setup can align, frame and number both sections.</summary>
        private static bool NativeSectionDecorationsEquivalent(WordSection previous, WordSection current) =>
            previous.VerticalAlignment == current.VerticalAlignment && NativePageBordersEquivalent(previous, current) &&
            ContinuesNativeLineNumbers(previous, current);

        private static bool CanMergeNativeContinuousSection(WordSection previous, WordSection current, WordPdfExportOptions? options, IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers, bool canContinueRunningStories) {
            if (current.BreakType != WordSectionBreakType.Continuous) {
                return false;
            }

            if (!NativePageSizesEquivalent(GetNativePageSize(previous, options), GetNativePageSize(current, options))) {
                return false;
            }

            (double Header, double Footer) previousExpansion = GetNativeHeaderFooterMarginExpansion(previous, options, listMarkers);
            (double Header, double Footer) currentExpansion = GetNativeHeaderFooterMarginExpansion(current, options, listMarkers);
            if (!NativeMarginsEquivalent(GetNativeMargins(previous, options, previousExpansion), GetNativeMargins(current, options, currentExpansion))) {
                return false;
            }

            if (WordXml.ParseInt32(current.Node().WChild("pgNumType").WAttr("start")).HasValue) {
                return false;
            }

            return NativeSectionPageNumberingEquivalent(previous, current) &&
                (NativeSectionHeaderFooterReferencesEquivalent(previous, current) ||
                 (canContinueRunningStories && CanContinueNativeDefaultHeaderStory(previous, current, options)));
        }

        /// <summary>
        /// Renders notes placed at the end of a section. Word collapses the next body paragraph
        /// with the body text before the notes, so the notes leave the body's spacing state as it was.
        /// </summary>
        private static void RenderNativeSectionEndNotes(NativeSpacingCollapseFlow flow, List<PdfFootnote> footnotes, WordSection section,
            NativeNoteNumbering numbering, WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fontMap) {
            var state = flow.CaptureState();
            RenderNativeFootnotes(flow, footnotes, section, numbering, options, defaults, fontMap);
            flow.RestoreState(state);
        }

        /// <summary>
        /// The space after that ends a section, which the next new-page section's first paragraph
        /// collapses against. An empty section-mark paragraph is not drawn, but its space after counts.
        /// </summary>
        private static double? GetNativeSectionOutgoingSpacingAfter(WordSection section, IReadOnlyList<WordElement> elements,
            NativeSpacingCollapseFlow flow, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            WordParagraph? sectionMark = elements.Count > 0 ? elements[elements.Count - 1] as WordParagraph : null;
            // The section's elements leave out a mark that follows a table.
            if (elements.Count > 0 && elements[elements.Count - 1] is WordTable && section.Node().Parent.Parent is var mark && mark.IsW("p"))
                sectionMark = section._document.ParagraphView(mark);
            return sectionMark != null && sectionMark.Node().Exists && IsSectionMarkOnly(sectionMark.Node())
                ? CreateNativeParagraphStyle(sectionMark, nativeDefaults, nativeFontMap).SpacingAfter?.ToPoints()
                : flow.PendingSpacingAfter;
        }

        private static PdfCore.PdfPageParity? GetNativeSectionStartParity(WordSection section) {
            int? restart = WordXml.ParseInt32(section.Node().WChild("pgNumType").WAttr("start")) is int start && start > 0 ? start : null;
            // Facing pages keep odd numbers on right-hand pages, so Word adds a blank page
            // whenever the section's first number would land on the wrong side. Without
            // facing pages a restart only renumbers: odd and even starts move the number
            // to the required parity, and next-page starts never add a page.
            bool facingPages = section._document.Settings.MirrorMargins || section.DocumentOddEvenSettingEnabled;
            if (section.BreakType == WordSectionBreakType.OddPage || section.BreakType == WordSectionBreakType.EvenPage) {
                if (restart.HasValue && !facingPages) return null;
                return section.BreakType == WordSectionBreakType.OddPage ? PdfCore.PdfPageParity.Odd : PdfCore.PdfPageParity.Even;
            }
            if (section.BreakType == WordSectionBreakType.NextPage && facingPages && restart.HasValue) {
                return restart.Value % 2 == 0 ? PdfCore.PdfPageParity.Even : PdfCore.PdfPageParity.Odd;
            }
            return null;
        }

        private static bool NativePageSizesEquivalent(global::OfficeIMO.OfficePageSize first, global::OfficeIMO.OfficePageSize second) =>
            NativeDoubleEquals(first.Width.ToPoints(), second.Width.ToPoints()) &&
            NativeDoubleEquals(first.Height.ToPoints(), second.Height.ToPoints());

        private static bool NativeMarginsEquivalent(global::OfficeIMO.OfficeInsets first, global::OfficeIMO.OfficeInsets second) =>
            NativeDoubleEquals(first.Left.ToPoints(), second.Left.ToPoints()) &&
            NativeDoubleEquals(first.Top.ToPoints(), second.Top.ToPoints()) &&
            NativeDoubleEquals(first.Right.ToPoints(), second.Right.ToPoints()) &&
            NativeDoubleEquals(first.Bottom.ToPoints(), second.Bottom.ToPoints());

        private static bool NativeDoubleEquals(double first, double second) =>
            Math.Abs(first - second) < 0.001D;

        private static bool NativeSectionHeaderFooterReferencesEquivalent(WordSection first, WordSection second) =>
            first.PageSetup.DifferentFirstPage == second.PageSetup.DifferentFirstPage &&
            (!HasNativeSectionStory(first, isFooter: false) || NativeDoubleEquals(checked((uint)(first.PageSetup.Margins.HeaderDistance.GetValueOrDefault().ToTwips())), checked((uint)(second.PageSetup.Margins.HeaderDistance.GetValueOrDefault().ToTwips())))) &&
            (!HasNativeSectionStory(first, isFooter: true) || NativeDoubleEquals(checked((uint)(first.PageSetup.Margins.FooterDistance.GetValueOrDefault().ToTwips())), checked((uint)(second.PageSetup.Margins.FooterDistance.GetValueOrDefault().ToTwips())))) &&
            NativeStoryNode(first.ResolveDefaultHeader()) == NativeStoryNode(second.ResolveDefaultHeader()) &&
            NativeStoryNode(first.ResolveDefaultFooter()) == NativeStoryNode(second.ResolveDefaultFooter()) &&
            (!first.PageSetup.DifferentFirstPage ||
                (NativeStoryNode(first.ResolveFirstHeader()) == NativeStoryNode(second.ResolveFirstHeader()) &&
                 NativeStoryNode(first.ResolveFirstFooter()) == NativeStoryNode(second.ResolveFirstFooter()))) &&
            (!first.DocumentOddEvenSettingEnabled ||
                (NativeStoryNode(first.ResolveEvenHeader()) == NativeStoryNode(second.ResolveEvenHeader()) &&
                 NativeStoryNode(first.ResolveEvenFooter()) == NativeStoryNode(second.ResolveEvenFooter())));

        private static bool HasNativeSectionStory(WordSection section, bool isFooter) => isFooter
            ? section.ResolveDefaultFooter() != null ||
                (section.PageSetup.DifferentFirstPage && section.ResolveFirstFooter() != null) ||
                (section.DocumentOddEvenSettingEnabled && section.ResolveEvenFooter() != null)
            : section.ResolveDefaultHeader() != null ||
                (section.PageSetup.DifferentFirstPage && section.ResolveFirstHeader() != null) ||
                (section.DocumentOddEvenSettingEnabled && section.ResolveEvenHeader() != null);

        private static bool NativeSectionPageNumberingEquivalent(WordSection first, WordSection second) =>
            NativeSectionChildEquivalent(first, second, "pgNumType");

        private static bool NativeSectionChildEquivalent(WordSection first, WordSection second, string localName) =>
            first.Node().WChild(localName).OuterXml().SequenceEqual(second.Node().WChild(localName).OuterXml());

        private static IReadOnlyList<WordElement> CollapseNativeParagraphElements(IEnumerable<WordElement> elements) {
            var collapsed = new List<WordElement>();
            var paragraphIndexes = new Dictionary<OfficeXmlNode, int>();

            foreach (WordElement element in elements) {
                if (element is WordParagraph paragraph && paragraph.Node() is { Exists: true } source) {
                    if (paragraphIndexes.TryGetValue(source, out int existingIndex)) {
                        if (ShouldReplaceNativeParagraphElement(collapsed[existingIndex], paragraph)) {
                            collapsed[existingIndex] = paragraph;
                        }

                        continue;
                    }

                    paragraphIndexes.Add(source, collapsed.Count);
                }

                collapsed.Add(element);
            }

            return collapsed;
        }

        private static bool ShouldReplaceNativeParagraphElement(WordElement existing, WordParagraph candidate) {
            if (existing is not WordParagraph existingParagraph) {
                return false;
            }

            if (string.IsNullOrEmpty(existingParagraph.Bookmark?.Name) &&
                !string.IsNullOrEmpty(candidate.Bookmark?.Name)) {
                return true;
            }

            return false;
        }

        private static WordElement? GetNextNativeRenderableElement(IReadOnlyList<WordElement> elements, int index) {
            for (int nextIndex = index + 1; nextIndex < elements.Count; nextIndex++) {
                WordElement next = elements[nextIndex];
                if (next is WordFootnote) {
                    continue;
                }

                return next;
            }

            return null;
        }

    }
}
