using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Word;

internal static partial class PdfWordConverter {
    internal static PdfWordConversionResult ConvertVisualPages(PdfCore.PdfDocument source, PdfWordExportOptions options) {
        var token = options.CancellationToken;
        token.ThrowIfCancellationRequested();
        var renderOptions = new PdfCore.PdfImageExportOptions {
            Scale = options.Dpi / 96D, PageSelector = options.ReadOptions?.PageSelection?.ToPageSelector(),
            MaxOutputs = options.MaxPages, MaxRasterPixels = options.MaxPixelsPerPage,
            RasterOverflowBehavior = global::OfficeIMO.Drawing.OfficeRasterOverflowBehavior.Throw,
            MaxOutputBytesPerPage = options.MaxOutputBytesPerPage, MaxOutputBytes = options.MaxTotalOutputBytes
        };
        var pages = source.Render.Pages(renderOptions, token);
        if (pages.Count == 0) throw new InvalidOperationException("Select at least one PDF page for visual Word conversion.");
        WordDocument target = WordDocument.Create();
        try {
            PdfCore.PdfDocumentInfo sourceInfo = source.Inspect(null, token);
            int[] selectedPageNumbers = pages.Select(static page => page.PageNumber).ToArray();
            var selectedPageNumberSet = new HashSet<int>(selectedPageNumbers);
            PdfCore.PdfDocumentProperties sourceMetadata = source.Reader.Metadata();
            if (options.IncludeMetadata) CopyMetadata(sourceMetadata, target);
            ReportMetadataFidelity(sourceMetadata, sourceInfo.HasXmpMetadata, options);
            ReportAttachmentsNotReconstructed(sourceInfo.AttachmentCount, options);
            if (sourceInfo.HasSecurityState) {
                AddWarning(options, "pdf-source-security-not-reconstructed", "Document/Security",
                    "PDF encryption, signature, permission, or revision state is not carried into the visual Word document.",
                    PdfCore.PdfConversionWarningSeverity.Warning, OfficeConversionLossKind.Omission);
            }
            if (sourceInfo.PageLabels.Any(label => pages.Any(page => page.PageNumber >= label.StartPageNumber))) {
                AddWarning(options, "pdf-page-labels-not-reconstructed", "Document/PageLabels",
                    "PDF page-label rules are not carried into the visual Word document.",
                    PdfCore.PdfConversionWarningSeverity.Warning, OfficeConversionLossKind.Omission);
            }
            if (sourceInfo.HasTaggedContent) {
                AddWarning(options, "pdf-tagged-structure-not-reconstructed", "Document/StructTreeRoot",
                    "PDF tagged accessibility structure is not copied into the visual Word document.",
                    PdfCore.PdfConversionWarningSeverity.Warning, OfficeConversionLossKind.Omission);
            }
            if (PdfCore.PdfPageRangeObjectFilter.CountDocumentActionsByPageNumbers(
                    sourceInfo, selectedPageNumbers) > 0) {
                AddWarning(options, "pdf-catalog-actions-not-reconstructed", "Document/CatalogActions",
                    "PDF document open and catalog actions are not copied into the visual Word document.",
                    PdfCore.PdfConversionWarningSeverity.Warning, OfficeConversionLossKind.Omission);
            }
            if (sourceInfo.FormFields.Any(static field => field.HasUnplacedContent) || sourceInfo.HasAcroFormXfa) {
                AddWarning(options, "pdf-form-definitions-not-reconstructed", "Document/Forms",
                    "PDF form definitions not attached to a page and XFA content are not copied into the visual Word document.",
                    PdfCore.PdfConversionWarningSeverity.Warning, OfficeConversionLossKind.Omission);
            }
            int selectedOutlineCount = PdfCore.PdfPageRangeObjectFilter.CountOutlinesByPageNumbers(
                sourceInfo.Outlines, selectedPageNumbers);
            if (selectedOutlineCount > 0 || sourceInfo.Outlines.Count == 0 && sourceInfo.HasOutlines) {
                AddWarning(options, "pdf-outline-hierarchy-not-reconstructed", "Document/Outlines",
                    "PDF outline navigation is not copied into the visual Word document.",
                    PdfCore.PdfConversionWarningSeverity.Warning, OfficeConversionLossKind.Omission);
            }
            PdfCore.PdfOptionalContentUsageSummary optionalContentUsage = source.InspectPagesForOptionalContentUsage(
                selectedPageNumbers, token);
            if (optionalContentUsage.PagesWithUsage > 0) {
                AddWarning(options, "pdf-optional-content-groups-flattened", "Document/OCProperties",
                    "PDF optional-content layer controls are flattened into visual Word page images.",
                    PdfCore.PdfConversionWarningSeverity.Warning, OfficeConversionLossKind.Omission);
            }
            if (!optionalContentUsage.IsComplete && sourceInfo.HasOptionalContent) {
                AddWarning(options, "pdf-optional-content-usage-inspection-inconclusive", "Document/OCProperties",
                    "Optional-content usage could not be fully inspected for the selected PDF pages. Any selected layer controls are flattened into visual Word page images.",
                    PdfCore.PdfConversionWarningSeverity.Warning, OfficeConversionLossKind.Approximation);
            }
            foreach (PdfCore.PdfPageInfo sourcePage in sourceInfo.Pages) {
                if (!selectedPageNumberSet.Contains(sourcePage.PageNumber)) continue;
                string sourcePath = "Page " + sourcePage.PageNumber + "/";
                if (sourcePage.LinkAnnotations.Count > 0 || sourcePage.Annotations.Any(static annotation =>
                        string.Equals(annotation.Subtype, "Link", StringComparison.OrdinalIgnoreCase)))
                    AddWarning(options, "pdf-links-not-reconstructed", sourcePath + "Links",
                        "PDF interactive links are not reconstructed in the visual Word document.",
                        PdfCore.PdfConversionWarningSeverity.Warning, OfficeConversionLossKind.Omission);
                if (sourcePage.FormWidgets.Count > 0 || sourcePage.Annotations.Any(static annotation =>
                        string.Equals(annotation.Subtype, "Widget", StringComparison.OrdinalIgnoreCase)))
                    AddWarning(options, "pdf-form-widgets-not-reconstructed", sourcePath + "Forms",
                        "PDF interactive form widgets are not reconstructed in the visual Word document.",
                        PdfCore.PdfConversionWarningSeverity.Warning, OfficeConversionLossKind.Omission);
                if (sourcePage.Annotations.Any(static annotation =>
                        !string.Equals(annotation.Subtype, "Link", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(annotation.Subtype, "Widget", StringComparison.OrdinalIgnoreCase)))
                    AddWarning(options, "pdf-annotations-not-reconstructed", sourcePath + "Annotations",
                        "PDF non-link annotations are not reconstructed in the visual Word document.",
                        PdfCore.PdfConversionWarningSeverity.Warning, OfficeConversionLossKind.Omission);
                if (sourcePage.PageActions.Count > 0)
                    AddWarning(options, "pdf-page-actions-not-reconstructed", sourcePath + "Actions",
                        "PDF page actions are not reconstructed in the visual Word document.",
                        PdfCore.PdfConversionWarningSeverity.Warning, OfficeConversionLossKind.Omission);
            }
            AddWarning(options, "visual-pages-not-editable", "Document",
                "PDF pages are embedded as images. Text, links, and forms are not editable Word objects.",
                PdfCore.PdfConversionWarningSeverity.Warning);
            for (int index = 0; index < pages.Count; index++) {
                token.ThrowIfCancellationRequested();
                PdfCore.PdfPageRenderResult page = pages[index];
                byte[] bytes = page.Bytes ?? throw new InvalidOperationException("A selected PDF page could not be rendered.");
                OfficeDrawing drawing = source.Render.Drawing(page.PageNumber);
                double width = drawing.Width, height = drawing.Height;
                // Word's supported physical page size is at most 22 inches in each dimension.
                if (!TryGetEditablePageSizeTwips(width, height, out uint widthTwips, out uint heightTwips))
                    throw new NotSupportedException("The selected PDF page is outside Word's supported physical page-size range.");
                WordSection section = index == 0 ? target.Sections[0] : target.AddSection(WordSectionBreakType.NextPage);
                section.PageSetup.Size.Orientation = width > height ? OfficePageOrientation.Landscape : OfficePageOrientation.Portrait;
                section.PageSetup.Size.Width = OfficeLength.Points(widthTwips / 20D);
                section.PageSetup.Size.Height = OfficeLength.Points(heightTwips / 20D);
                section.PageSetup.Margins.Left = section.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Zero;
                section.PageSetup.Margins.Top = section.PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Zero;
                section.PageSetup.Margins.HeaderDistance = section.PageSetup.Margins.FooterDistance = global::OfficeIMO.OfficeLength.Zero;
                WordParagraph paragraph = target.AddParagraph();
                paragraph.LineSpacingBefore = paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
                paragraph.LineSpacing = WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(1));
                using var stream = new MemoryStream(bytes, writable: false);
                WordImage image = paragraph.AddImage(stream, "page-" + page.PageNumber + ".png", OfficeIMO.OfficeLength.Pixels(width * 96D / 72D), OfficeIMO.OfficeLength.Pixels(height * 96D / 72D), options: new OfficeIMO.Word.WordImageOptions { Wrapping = WordImageTextWrapping.InFrontOfText, AltText = "PDF page " + page.PageNumber });
                image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
                image.HorizontalPositionOffset = image.VerticalPositionOffset = OfficeLength.Zero;
                foreach (string diagnostic in page.Diagnostics)
                    AddWarning(options, "visual-page-rendering", "Page " + page.PageNumber, diagnostic, PdfCore.PdfConversionWarningSeverity.Warning);
            }
            token.ThrowIfCancellationRequested();
            return new PdfWordConversionResult(target, options.Report);
        } catch { target.Dispose(); throw; }
    }
}
