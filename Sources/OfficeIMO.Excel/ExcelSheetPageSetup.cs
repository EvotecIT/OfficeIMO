using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Drawing;

#pragma warning disable RS0026
namespace OfficeIMO.Excel {
    /// <summary>
    /// Page setup of a worksheet: paper, orientation, scaling, margins, print area and titles, print options,
    /// and headers and footers. Values are read from and written to the worksheet directly.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelSheetPageSetup {
        private readonly ExcelSheet _sheet;

        internal ExcelSheetPageSetup(ExcelSheet sheet) {
            _sheet = sheet;
            Header = new ExcelHeaderFooter(sheet, ExcelHeaderFooterKind.OddHeader);
            Footer = new ExcelHeaderFooter(sheet, ExcelHeaderFooterKind.OddFooter);
            FirstPageHeader = new ExcelHeaderFooter(sheet, ExcelHeaderFooterKind.FirstHeader);
            FirstPageFooter = new ExcelHeaderFooter(sheet, ExcelHeaderFooterKind.FirstFooter);
            EvenPageHeader = new ExcelHeaderFooter(sheet, ExcelHeaderFooterKind.EvenHeader);
            EvenPageFooter = new ExcelHeaderFooter(sheet, ExcelHeaderFooterKind.EvenFooter);
        }

        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        /// <summary>Gets the physical dimensions of a paper size.</summary>
        /// <param name="paperSize">The paper size to resolve.</param>
        /// <param name="pageSize">The page dimensions when the paper size has known dimensions.</param>
        /// <returns><see langword="true"/> when the paper size has known dimensions.</returns>
        public static bool TryGetPageSize(ExcelPaperSize paperSize, out OfficePageSize pageSize) =>
            ExcelPageSetupGeometry.TryResolvePageSize(paperSize, out pageSize);

        private T ReadSetup<T>(Func<OfficeXmlNode, T> read) =>
            _sheet.ReadWorksheetObject(worksheet => read(worksheet.Child(Spreadsheet, "pageSetup")), readsCells: false);

        private uint? ReadFitDimension(string name) =>
            _sheet.ReadWorksheetObject(worksheet =>
                worksheet.Child(Spreadsheet, "sheetPr").Child(Spreadsheet, "pageSetUpPr").BooleanAttribute("fitToPage") == true
                    ? worksheet.Child(Spreadsheet, "pageSetup").UInt32Attribute(name) ?? 1U
                    : (uint?)null, readsCells: false);

        /// <summary>Page orientation; null when the worksheet does not store one (Excel prints portrait).</summary>
        public OfficePageOrientation? Orientation {
            get => ReadSetup<OfficePageOrientation?>(setup => setup.Attribute("orientation") switch {
                "landscape" => OfficePageOrientation.Landscape,
                "portrait" => OfficePageOrientation.Portrait,
                _ => null
            });
            set {
                if (value.HasValue) _sheet.SetOrientationCore(value.Value);
                else _sheet.ClearPageSetupAttribute("orientation");
            }
        }

        /// <summary>Known paper size; null when none is stored or the stored code has no <see cref="ExcelPaperSize"/> value.</summary>
        public ExcelPaperSize? PaperSize {
            get => PaperSizeCode is uint code && Enum.IsDefined(typeof(ExcelPaperSize), code) ? (ExcelPaperSize)code : null;
            set {
                if (value.HasValue) _sheet.SetPaperSizeCore(value.Value);
                else _sheet.ClearPageSetupAttribute("paperSize");
            }
        }

        /// <summary>Stored OpenXML paper-size code, including codes without an <see cref="ExcelPaperSize"/> value.</summary>
        public uint? PaperSizeCode => ReadSetup(setup => setup.UInt32Attribute("paperSize"));

        /// <summary>
        /// Pages to fit horizontally when fit-to-page is on; null when it is off. Setting a value turns fit-to-page on.
        /// An omitted dimension defaults to one; zero leaves the axis unlimited.
        /// </summary>
        public uint? FitToWidth {
            get => ReadFitDimension("fitToWidth");
            set => _sheet.SetFitToPageDimension(width: true, value);
        }

        /// <summary>
        /// Pages to fit vertically when fit-to-page is on; null when it is off. Setting a value turns fit-to-page on.
        /// An omitted dimension defaults to one; zero leaves the axis unlimited.
        /// </summary>
        public uint? FitToHeight {
            get => ReadFitDimension("fitToHeight");
            set => _sheet.SetFitToPageDimension(width: false, value);
        }

        /// <summary>Manual print scale percentage (10-400); null when none is stored.</summary>
        public uint? Scale {
            get => ReadSetup(setup => setup.UInt32Attribute("scale"));
            set {
                if (value.HasValue) _sheet.SetPageSetupCore(scale: value.Value);
                else _sheet.ClearPageSetupAttribute("scale");
            }
        }

        /// <summary>Order in which multi-page sheets print; null when none is stored.</summary>
        public ExcelPageOrder? PageOrder {
            get => ReadSetup<ExcelPageOrder?>(setup => setup.Attribute("pageOrder") switch {
                "overThenDown" => ExcelPageOrder.OverThenDown,
                "downThenOver" => ExcelPageOrder.DownThenOver,
                _ => null
            });
            set {
                if (value.HasValue) _sheet.SetPageSetupCore(pageOrder: value.Value);
                else _sheet.ClearPageSetupAttribute("pageOrder");
            }
        }

        /// <summary>Page margins; null when the worksheet does not store them.</summary>
        public ExcelSheetPageMargins? Margins => _sheet.ReadWorksheetObject<ExcelSheetPageMargins?>(worksheet => {
            OfficeXmlNode margins = worksheet.Child(Spreadsheet, "pageMargins");
            return margins.IsNone ? null : new ExcelSheetPageMargins {
                Left = OfficeLength.Inches(margins.DoubleAttribute("left") ?? 0D),
                Right = OfficeLength.Inches(margins.DoubleAttribute("right") ?? 0D),
                Top = OfficeLength.Inches(margins.DoubleAttribute("top") ?? 0D),
                Bottom = OfficeLength.Inches(margins.DoubleAttribute("bottom") ?? 0D),
                HeaderDistance = OfficeLength.Inches(margins.DoubleAttribute("header") ?? 0D),
                FooterDistance = OfficeLength.Inches(margins.DoubleAttribute("footer") ?? 0D)
            };
        }, readsCells: false);

        /// <summary>Sets physical page margins. Omitted header and footer margins are 0.3 inches.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelSheetPageSetup SetMargins(OfficeLength left, OfficeLength right, OfficeLength top, OfficeLength bottom, OfficeLength? header = null, OfficeLength? footer = null) {
            _sheet.SetMarginsCore(left, right, top, bottom, header, footer);
            return this;
        }

        /// <summary>Sets the margins of one of Excel's margin presets.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelSheetPageSetup SetMargins(ExcelMarginPreset preset) {
            _sheet.SetMarginsPresetCore(preset);
            return this;
        }

        /// <summary>
        /// Print area as stored, with one or more comma-separated areas; null when none is set. Setting null removes it.
        /// </summary>
        public string? PrintArea {
            get => _sheet.GetPrintAreaText();
            set {
                if (value == null) _sheet.Document.RemovePrintArea(_sheet);
                else _sheet.Document.SetPrintAreaCore(_sheet, value);
            }
        }

        /// <summary>The separate print areas in their stored order; empty when none is set.</summary>
        public IReadOnlyList<string> PrintAreas => _sheet.GetPrintAreaParts();

        /// <summary>Rows and columns repeated on every printed page.</summary>
        public ExcelPrintTitles PrintTitles => _sheet.ReadPrintTitles();

        /// <summary>Sets the rows and columns repeated on every printed page; nulls on both axes clear them.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelSheetPageSetup SetPrintTitles(int? firstRow, int? lastRow, int? firstColumn = null, int? lastColumn = null) {
            _sheet.Document.SetPrintTitlesCore(_sheet, firstRow, lastRow, firstColumn, lastColumn);
            return this;
        }

        /// <summary>Whether cell gridlines print.</summary>
        public bool PrintGridLines {
            get => _sheet.ReadPrintOptions().PrintGridLines ?? false;
            set => _sheet.SetPrintOptionsCore(printGridLines: value);
        }

        /// <summary>Whether row and column headings print.</summary>
        public bool PrintHeadings {
            get => _sheet.ReadPrintOptions().PrintHeadings ?? false;
            set => _sheet.SetPrintOptionsCore(printHeadings: value);
        }

        /// <summary>Whether the printed sheet is centered horizontally on the page.</summary>
        public bool HorizontalCentered {
            get => _sheet.ReadPrintOptions().HorizontalCentered ?? false;
            set => _sheet.SetPrintOptionsCore(horizontalCentered: value);
        }

        /// <summary>Whether the printed sheet is centered vertically on the page.</summary>
        public bool VerticalCentered {
            get => _sheet.ReadPrintOptions().VerticalCentered ?? false;
            set => _sheet.SetPrintOptionsCore(verticalCentered: value);
        }

        /// <summary>Applies a print layout preset, such as Report or Wide, with optional overrides.</summary>
        public ExcelSheetPageSetup ApplyLayout(ExcelPrintLayoutOptions options) {
            _sheet.ApplyPrintLayoutCore(options);
            return this;
        }

        /// <summary>Applies a print layout preset and an optional print area.</summary>
        public ExcelSheetPageSetup ApplyLayout(ExcelPrintLayoutPreset preset, string? printArea = null) {
            _sheet.ApplyPrintLayoutPresetCore(preset, printArea);
            return this;
        }

        /// <summary>Header on every page, or on odd pages when <see cref="DifferentOddAndEvenPages"/> is on.</summary>
        public ExcelHeaderFooter Header { get; }

        /// <summary>Footer on every page, or on odd pages when <see cref="DifferentOddAndEvenPages"/> is on.</summary>
        public ExcelHeaderFooter Footer { get; }

        /// <summary>Header on the first page; writing text turns <see cref="DifferentFirstPage"/> on.</summary>
        public ExcelHeaderFooter FirstPageHeader { get; }

        /// <summary>Footer on the first page; writing text turns <see cref="DifferentFirstPage"/> on.</summary>
        public ExcelHeaderFooter FirstPageFooter { get; }

        /// <summary>Header on even pages; writing text turns <see cref="DifferentOddAndEvenPages"/> on.</summary>
        public ExcelHeaderFooter EvenPageHeader { get; }

        /// <summary>Footer on even pages; writing text turns <see cref="DifferentOddAndEvenPages"/> on.</summary>
        public ExcelHeaderFooter EvenPageFooter { get; }

        /// <summary>
        /// Whether the first page uses its own header and footer. Turning it on copies the running header and
        /// footer into a missing first-page variant; existing first-page text is kept when it is turned off.
        /// </summary>
        public bool DifferentFirstPage {
            get => ReadHeaderFooterFlag("differentFirst") ?? false;
            set => _sheet.SetHeaderCore(differentFirstPage: value);
        }

        /// <summary>
        /// Whether even pages use their own header and footer. Turning it on copies the running header and footer
        /// into a missing even-page variant; existing even-page text is kept when it is turned off.
        /// </summary>
        public bool DifferentOddAndEvenPages {
            get => ReadHeaderFooterFlag("differentOddEven") ?? false;
            set => _sheet.SetHeaderCore(differentOddEven: value);
        }

        /// <summary>Whether headers and footers align with the page margins.</summary>
        public bool AlignHeaderFooterWithMargins {
            get => ReadHeaderFooterFlag("alignWithMargins") ?? true;
            set => _sheet.SetHeaderCore(alignWithMargins: value);
        }

        /// <summary>Whether headers and footers scale with the document.</summary>
        public bool ScaleHeaderFooterWithDocument {
            get => ReadHeaderFooterFlag("scaleWithDoc") ?? true;
            set => _sheet.SetHeaderCore(scaleWithDocument: value);
        }

        private bool? ReadHeaderFooterFlag(string name) =>
            _sheet.ReadWorksheetObject(worksheet => worksheet.Child(Spreadsheet, "headerFooter").BooleanAttribute(name), readsCells: false);
    }

    internal enum ExcelHeaderFooterKind {
        OddHeader,
        OddFooter,
        FirstHeader,
        FirstFooter,
        EvenHeader,
        EvenFooter
    }

    /// <summary>One header or footer of a worksheet, with left, center and right sections.</summary>
    public sealed class ExcelHeaderFooter {
        internal ExcelHeaderFooter(ExcelSheet sheet, ExcelHeaderFooterKind kind) {
            Left = new ExcelHeaderFooterSection(sheet, kind, ExcelHeaderFooterPosition.Left);
            Center = new ExcelHeaderFooterSection(sheet, kind, ExcelHeaderFooterPosition.Center);
            Right = new ExcelHeaderFooterSection(sheet, kind, ExcelHeaderFooterPosition.Right);
        }

        /// <summary>Left section.</summary>
        public ExcelHeaderFooterSection Left { get; }

        /// <summary>Center section.</summary>
        public ExcelHeaderFooterSection Center { get; }

        /// <summary>Right section.</summary>
        public ExcelHeaderFooterSection Right { get; }
    }

    /// <summary>A left, center or right section of a header or footer: text with Excel codes, and an optional picture.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelHeaderFooterSection {
        private readonly ExcelSheet _sheet;
        private readonly ExcelHeaderFooterKind _kind;

        internal ExcelHeaderFooterSection(ExcelSheet sheet, ExcelHeaderFooterKind kind, ExcelHeaderFooterPosition position) {
            _sheet = sheet;
            _kind = kind;
            Position = position;
        }

        /// <summary>Which section this is.</summary>
        public ExcelHeaderFooterPosition Position { get; }

        /// <summary>
        /// Section text. Excel codes such as &amp;P (page), &amp;N (pages), &amp;D (date), &amp;A (sheet name) and
        /// &amp;G (picture) are kept; other ampersands are written literally. An empty string clears the section.
        /// </summary>
        public string Text {
            get => _sheet.GetHeaderFooterSectionText(_kind, Position);
            set => _sheet.SetHeaderFooterSectionText(_kind, Position, value ?? string.Empty);
        }

        /// <summary>The section picture; null when it has none. Pictures are supported in the running header and footer.</summary>
        public ExcelHeaderFooterImageInfo? Image => _sheet.GetHeaderFooterSectionImage(_kind, Position);

        /// <summary>Sets the section picture and adds the &amp;G placeholder to its text. The image format is detected from the bytes.</summary>
        /// <param name="imageBytes">Image bytes.</param>
        /// <param name="width">Optional physical width; inferred from the image when omitted.</param>
        /// <param name="height">Optional physical height; inferred from the image when omitted.</param>
        /// <exception cref="NotSupportedException">The section belongs to a first-page or even-page variant.</exception>
        [PowerForge.Fluent.FluentMutator]
        internal void SetImage(byte[] imageBytes, OfficeLength? width = null, OfficeLength? height = null) {
            (byte[] bytes, string contentType) = ExcelSheet.PrepareReplacementImage(imageBytes, null, null, nameof(imageBytes));
            if (RequireRunningHeaderOrFooter()) _sheet.SetHeaderImageCore(Position, bytes, contentType, width, height);
            else _sheet.SetFooterImageCore(Position, bytes, contentType, width, height);
        }

        /// <summary>Downloads an image and sets it as the section picture.</summary>
        /// <param name="uri">The HTTP or HTTPS image address.</param>
        /// <param name="width">Optional physical width; inferred from the image when omitted.</param>
        /// <param name="height">Optional physical height; inferred from the image when omitted.</param>
        /// <param name="remoteOptions">Network policy for the download; null uses the default policy.</param>
        /// <param name="cancellationToken">Cancels the download.</param>
        public Task SetImageAsync(Uri uri, OfficeLength? width = null, OfficeLength? height = null,
            OfficeRemoteLoadOptions? remoteOptions = null, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(uri);
            return SetImageFromUrlCoreAsync(uri.OriginalString, remoteOptions, width, height, cancellationToken);
        }

        private Task SetImageFromUrlCoreAsync(string url, OfficeRemoteLoadOptions? options, OfficeLength? width, OfficeLength? height, CancellationToken cancellationToken) {
            return RequireRunningHeaderOrFooter()
                ? _sheet.SetHeaderImageFromUrlCoreAsync(Position, url, options, width, height, cancellationToken)
                : _sheet.SetFooterImageFromUrlCoreAsync(Position, url, options, width, height, cancellationToken);
        }

        /// <summary>Returns true for the running header and false for the running footer.</summary>
        private bool RequireRunningHeaderOrFooter() {
            if (_kind == ExcelHeaderFooterKind.OddHeader) return true;
            if (_kind == ExcelHeaderFooterKind.OddFooter) return false;
            throw new NotSupportedException("Pictures are supported in the running header and footer only.");
        }
    }
}
#pragma warning restore RS0026
