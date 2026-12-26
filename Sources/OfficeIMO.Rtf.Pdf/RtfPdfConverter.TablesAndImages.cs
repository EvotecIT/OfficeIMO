using PdfCore = OfficeIMO.Pdf;
using OfficeIMO.Drawing;

namespace OfficeIMO.Rtf.Pdf;

internal static partial class RtfPdfConverter {
    private static void RenderTable(RtfDocument document, RtfTable table, PdfCore.PdfDocument pdf, RtfPdfExportOptions options, PdfRenderState state) {
        if (BuildTable(document, table, options, state) is { } block) pdf.Table(block.Cells.Select(static row => row.ToArray()), block.Alignment, block.Style);
    }

    private static PdfCore.TableBlock? BuildTable(RtfDocument document, RtfTable table, RtfPdfExportOptions options, PdfRenderState state) {
        RtfTableTraversalGuard.EnsureGridSize(table);
        RtfTableGrid grid = RtfTableGrid.Create(table);
        // A row whose cells all continue a merge from above has nothing to write and takes no part in the row spans.
        bool[] writtenRows = grid.Rows.Select(row => row.Any(cell => !cell.IsCovered)).ToArray();
        // The PDF layout keeps room for every grid column in every row it gets.
        RtfTableTraversalGuard.EnsureGridSize(grid.ColumnCount, writtenRows.Count(static written => written),
            grid.Rows.Where((_, index) => writtenRows[index]).Sum(static row => (long)row.Count));
        bool[] blockRows = FindBlockRows(document, table, grid, state.InColumns, options);
        List<PdfCore.PdfTableCell[]> rows = new List<PdfCore.PdfTableCell[]>();
        for (int rowIndex = 0; rowIndex < grid.Rows.Count; rowIndex++) {
            if (!writtenRows[rowIndex]) continue;
            var cells = new List<PdfCore.PdfTableCell>();
            int start = grid.Rows[rowIndex][0].Column;
            if (start > 0) cells.Add(new PdfCore.PdfTableCell(string.Empty, columnSpan: start));
            foreach (RtfTableGridCell cell in grid.Rows[rowIndex]) {
                if (cell.IsCovered) continue;
                if (blockRows[rowIndex]) {
                    cells.Add(new PdfCore.PdfTableCell(Array.Empty<PdfCore.PdfTextRun>(), null, columnSpan: cell.ColumnSpan,
                        blocks: BuildCellBlocks(document, cell.Source, options, state)));
                    continue;
                }
                List<PdfCore.PdfTableCellParagraph> paragraphs = BuildCellParagraphs(document, cell.Source, options, state, out List<PdfCore.PdfTextRun> runs);
                List<PdfCore.PdfTableCellImage> images = BuildCellImages(cell.Source, options);
                int rowSpan = 0;
                for (int index = rowIndex; index < rowIndex + cell.RowSpan; index++) if (writtenRows[index]) rowSpan++;
                cells.Add(new PdfCore.PdfTableCell(runs, paragraphs, columnSpan: cell.ColumnSpan, rowSpan: rowSpan, images: images));
            }
            rows.Add(cells.ToArray());
        }

        return rows.Count == 0 ? null
            : new PdfCore.TableBlock(rows, RtfPdfMapping.ToPdfTableAlignment(table), RtfPdfMapping.ToPdfTableStyle(document, table, grid, options));
    }

    /// <summary>
    /// Finds the rows whose cells hold paragraph borders, shading or nested tables and are laid out as ordered blocks.
    /// The PDF engine lays out blocks neither in rows with vertical merges nor inside columns, nor under a caller's
    /// table style that fixes heights, shrinks text, or adds a caption or position. Those rows keep plain cell paragraphs.
    /// </summary>
    private static bool[] FindBlockRows(RtfDocument document, RtfTable table, RtfTableGrid grid, bool inColumns, RtfPdfExportOptions options) {
        var result = new bool[grid.Rows.Count];
        if (inColumns || options.PdfOptions is { HasExplicitDefaultTableStyle: true, DefaultTableStyle: { } style } &&
            (style.Position != null || !style.ConsumesVerticalFlow || style.Caption != null || style.ShrinkTextToFit || style.FixedRowHeights != null)) return result;
        int merged = 0;
        for (int row = 0; row < result.Length; row++) {
            foreach (RtfTableGridCell cell in grid.Rows[row]) if (!cell.IsCovered && cell.RowSpan > 1) merged = Math.Max(merged, row + cell.RowSpan);
            result[row] = row >= merged &&
                grid.Rows[row].Any(cell => !cell.IsCovered && cell.Source.Blocks.Any(block => block is RtfTable || block is RtfParagraph paragraph && IsDecorated(document, paragraph))) &&
                grid.Rows[row].All(cell => cell.IsCovered || LeavesRoomForContent(table.Rows[row], cell));
        }
        return result;

        bool LeavesRoomForContent(RtfTableRow row, RtfTableGridCell cell) {
            if (grid.Edges == null) return true;
            int width = grid.Edges[cell.Column + cell.ColumnSpan] - grid.Edges[cell.Column];
            int left = Math.Max(0, cell.Source.PaddingLeftTwips ?? row.PaddingLeftTwips ?? row.CellGapTwips ?? 0);
            int right = Math.Max(0, cell.Source.PaddingRightTwips ?? row.PaddingRightTwips ?? row.CellGapTwips ?? 0);
            return width - left - right > 20;
        }
    }

    /// <summary>Builds the paragraphs, pictures and nested tables of one cell in source order.</summary>
    private static List<PdfCore.IPdfBlock> BuildCellBlocks(RtfDocument document, RtfTableCell cell, RtfPdfExportOptions options, PdfRenderState state) {
        var blocks = new List<PdfCore.IPdfBlock>();
        for (int index = 0; index < cell.Blocks.Count; index++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            IRtfBlock? previous = index > 0 ? cell.Blocks[index - 1] : null;
            IRtfBlock? next = index + 1 < cell.Blocks.Count ? cell.Blocks[index + 1] : null;
            if (cell.Blocks[index] is RtfTable nested) {
                if (BuildTable(document, nested, options, state) is { } table) blocks.Add(table);
            } else if (cell.Blocks[index] is RtfParagraph paragraph) {
                // The empty paragraph that has to end a cell after a nested table takes no line of its own, unless it is a list item.
                if (previous is RtfTable && next == null && paragraph.Inlines.Count == 0 && !IsDecorated(document, paragraph) &&
                    document.ResolveListFormatting(paragraph) == null) continue;
                RecordParagraphBarTabDiagnostic(document, paragraph, options);
                var runs = new List<PdfCore.PdfTextRun>();
                AppendParagraphRuns(document, paragraph, runs, options, state);
                List<PdfCore.ImageBlock> images = BuildCellImages(paragraph, options).Select(static image => new PdfCore.ImageBlock(image.Bytes,
                    image.Width.ToPoints(), image.Height.ToPoints(), image.Info, ScaleToCell(image.Style))).ToList();
                if (images.Count == 0 || runs.Count > 0 || IsDecorated(document, paragraph)) {
                    bool hasText = runs.Count > 0;
                    EnsureParagraphLineBoxStrut(document, paragraph, runs, state);
                    (PdfCore.PdfParagraphStyle style, OfficeAlignment align, PdfCore.PdfPanelStyle? panel) =
                        PrepareParagraph(document, paragraph, runs, state.FontOptions, options, previous, next, inCell: true);
                    var content = new List<PdfCore.IPdfBlock>();
                    if (images.Count == 0 || hasText) content.Add(new PdfCore.RichParagraphBlock(runs, align, null, style));
                    if (panel != null) {
                        // The pictures of the paragraph stand inside its borders and shading.
                        content.AddRange(images);
                        images.Clear();
                        content = new List<PdfCore.IPdfBlock> { new PdfCore.ContainerBlock(content, panel) };
                    }
                    blocks.AddRange(content);
                }
                blocks.AddRange(images);
            }
        }
        return blocks;

        static PdfCore.PdfImageStyle ScaleToCell(PdfCore.PdfImageStyle? style) {
            style = style?.Clone() ?? new PdfCore.PdfImageStyle();
            style.ScaleDownToFit = true;
            return style;
        }
    }

    private static void RenderImage(RtfImage image, PdfCore.PdfDocument pdf, RtfPdfExportOptions options, OfficeAlignment align = OfficeAlignment.Left) {
        if (!TryGetRenderableImage(image, options, "Image", out byte[] imageBytes)) {
            return;
        }

        RtfImageLayout layout = image.ResolveLayout(options.DefaultImageWidth, options.DefaultImageHeight);
        pdf.Image(imageBytes, layout.VisibleWidthTwips!.Value / 20d, layout.VisibleHeightTwips!.Value / 20d,
            align is OfficeAlignment.Center or OfficeAlignment.Right ? align : null, style: GetImageStyle(image, layout));
    }

    /// <summary>Uses the common payload/crop owner while keeping an RTF picture in its source paragraph's inline order.</summary>
    private static void AppendInlineImage(RtfImage image, List<PdfCore.PdfTextRun> runs, RtfPdfExportOptions options,
        RtfParagraph paragraph, int inlineIndex) {
        PdfCore.PdfTextRun? prepared = PrepareRunningInlineImage(image, options, paragraph, inlineIndex);
        if (prepared != null) runs.Add(prepared);
    }

    /// <summary>Shares the actual inline element with admission without invoking an image converter twice.</summary>
    private static PdfCore.PdfTextRun? PrepareRunningInlineImage(RtfImage image, RtfPdfExportOptions options,
        RtfParagraph paragraph, int inlineIndex) {
        if (!options.PreparedRunningImages.TryGetValue(paragraph, out var occurrences)) {
            occurrences = new Dictionary<int, PdfCore.PdfTextRun?>();
            options.PreparedRunningImages.Add(paragraph, occurrences);
        }
        if (occurrences.TryGetValue(inlineIndex, out PdfCore.PdfTextRun? prepared)) return prepared;
        if (TryGetRenderableImage(image, options, "HeaderFooter/Paragraph/Image", out byte[] imageBytes)) {
            RtfImageLayout layout = image.ResolveLayout(options.DefaultImageWidth, options.DefaultImageHeight);
            // Native RTF pictures retain their complete authored frame on exact
            // lines. The DrawingML paragraph-fragment crop is a different carrier.
            var inline = new PdfCore.PdfInlineImage(imageBytes, OfficeLength.Points(layout.VisibleWidthTwips!.Value / 20d),
                OfficeLength.Points(layout.VisibleHeightTwips!.Value / 20d), GetImageStyle(image, layout), baselineOffset: OfficeLength.Zero) {
                ClipToParagraphFragment = false
            };
            prepared = PdfCore.PdfTextRun.Inline(inline);
        }
        occurrences.Add(inlineIndex, prepared);
        return prepared;
    }

    /// <summary>Retains each cell paragraph's layout while collecting its runs and note references only once.</summary>
    private static List<PdfCore.PdfTableCellParagraph> BuildCellParagraphs(RtfDocument document, RtfTableCell cell, RtfPdfExportOptions options, PdfRenderState state, out List<PdfCore.PdfTextRun> runs) {
        runs = new List<PdfCore.PdfTextRun>();
        var paragraphs = new List<PdfCore.PdfTableCellParagraph>();
        for (int index = 0; index < cell.Blocks.Count; index++) {
            IRtfBlock block = cell.Blocks[index];
            var paragraphRuns = new List<PdfCore.PdfTextRun>();
            PdfCore.PdfTableCellParagraph? cellParagraph = null;
            if (block is RtfParagraph paragraph) {
                RecordParagraphBarTabDiagnostic(document, paragraph, options);
                ReportCellParagraphDecorations(document, paragraph, options);
                AppendParagraphRuns(document, paragraph, paragraphRuns, options, state);
                EnsureParagraphLineBoxStrut(document, paragraph, paragraphRuns, state);
                cellParagraph = ToCellParagraph(document, paragraph, paragraphRuns, state.FontOptions, options,
                    index > 0 ? cell.Blocks[index - 1] as RtfParagraph : null, index + 1 < cell.Blocks.Count ? cell.Blocks[index + 1] as RtfParagraph : null);
            } else if (block is RtfTable nestedTable) {
                paragraphRuns.Add(PdfCore.PdfTextRun.Create(FlattenNestedTableText(document, nestedTable, options)));
                cellParagraph = new PdfCore.PdfTableCellParagraph(paragraphRuns);
                AddConversionWarning(
                    options,
                    "NestedTableFlattened",
                    "TableCell/NestedTable",
                    "A nested RTF table in a vertically merged row, in a table inside columns or under a table style that rules it out was flattened to delimited text in its PDF table cell.",
                    RtfConversionAction.Flattened);
            }

            if (cellParagraph != null) {
                if (paragraphs.Count > 0) runs.Add(PdfCore.PdfTextRun.LineBreak());
                runs.AddRange(paragraphRuns);
                paragraphs.Add(cellParagraph);
            }
        }

        if (paragraphs.Count == 0) {
            runs.Add(PdfCore.PdfTextRun.Create(string.Empty));
            paragraphs.Add(new PdfCore.PdfTableCellParagraph(runs));
        }

        return paragraphs;
    }

    /// <summary>Projects the common resolved paragraph style into the PDF table paragraph contract.</summary>
    private static PdfCore.PdfTableCellParagraph ToCellParagraph(RtfDocument document, RtfParagraph paragraph,
        List<PdfCore.PdfTextRun> runs, PdfCore.PdfCreateOptions pageOptions, RtfPdfExportOptions options, RtfParagraph? previous, RtfParagraph? next, bool dropSpacingAfter = false) {
        RtfParagraph formatting = document.GetParagraphFormatting(paragraph);
        PdfCore.PdfParagraphStyle style = RtfPdfMapping.ToPdfParagraphStyle(document, paragraph, runs, pageOptions);
        ApplyAdjacentSpacing(document, paragraph, formatting, previous, next, style, pageOptions, options);
        // Automatic spacing separates paragraphs but adds nothing below the last one of a cell.
        double spacingAfter = style.SpacingAfter?.ToPoints() ?? (next == null ? 0D : PdfCore.PdfWriter.GetAutomaticParagraphSpacingAfter(style, pageOptions));
        return new PdfCore.PdfTableCellParagraph(
            runs,
            spacingAfter: global::OfficeIMO.OfficeLength.Points(dropSpacingAfter ? 0D : spacingAfter),
            alignment: RtfPdfMapping.ToPdfAlign(formatting.Alignment),
            spacingBefore: global::OfficeIMO.OfficeLength.Points(style?.SpacingBefore.GetValueOrDefault().ToPoints() ?? 0D),
            leftIndent: global::OfficeIMO.OfficeLength.Points(style?.IndentStart.ToPoints() ?? 0D),
            rightIndent: global::OfficeIMO.OfficeLength.Points(style?.IndentEnd.ToPoints() ?? 0D),
            firstLineIndent: global::OfficeIMO.OfficeLength.Points(style?.FirstLineIndent.ToPoints() ?? 0D),
            lineHeight: style?.LineHeight,
            defaultTabStopWidth: style?.DefaultTabStopWidth,
            tabStops: style?.TabStops,
            fontSize: style?.FontSize,
            lineSpacing: style?.LayoutLineSpacing,
            widowControl: style?.WidowControl,
            keepTogether: style?.KeepTogether ?? false,
            keepWithNext: style?.KeepWithNext ?? false);
    }

    private static string FlattenNestedTableText(RtfDocument document, RtfTable table, RtfPdfExportOptions options) {
        return string.Join(" / ", table.Rows.Select(row =>
            string.Join(" | ", row.Cells.Select(cell =>
                string.Join(" ", cell.Blocks.Select(block => {
                    if (block is RtfParagraph paragraph) {
                        RecordParagraphBarTabDiagnostic(document, paragraph, options,
                            omittedSource: "TableCell/NestedTable/Paragraph/Tabs");
                        return paragraph.ToPlainText();
                    }
                    return block is RtfTable nested ? FlattenNestedTableText(document, nested, options) : string.Empty;
                })
                    .Where(text => !string.IsNullOrWhiteSpace(text)))))));
    }

    private static List<PdfCore.PdfTableCellImage> BuildCellImages(RtfTableCell cell, RtfPdfExportOptions options) =>
        cell.Paragraphs.SelectMany(paragraph => BuildCellImages(paragraph, options)).ToList();

    private static List<PdfCore.PdfTableCellImage> BuildCellImages(RtfParagraph paragraph, RtfPdfExportOptions options) {
        var images = new List<PdfCore.PdfTableCellImage>();
        foreach (IRtfInline inline in paragraph.Inlines) {
            if (inline is RtfImage image && TryGetRenderableImage(image, options, "TableCell/Image", out byte[] imageBytes)) {
                RtfImageLayout layout = image.ResolveLayout(options.DefaultImageWidth, options.DefaultImageHeight);
                images.Add(new PdfCore.PdfTableCellImage(imageBytes, OfficeLength.Points(layout.VisibleWidthTwips!.Value / 20d), OfficeLength.Points(layout.VisibleHeightTwips!.Value / 20d), GetImageStyle(image, layout)));
            }
        }

        return images;
    }

    private static bool TryGetRenderableImage(RtfImage image, RtfPdfExportOptions options, string source, out byte[] imageBytes, RtfImageLayout? layout = null) {
        if (!TryGetImagePayload(image, options, source, out imageBytes)) return false;
        try {
            layout ??= image.ResolveLayout(options.DefaultImageWidth, options.DefaultImageHeight);
            if (!HasNegativeImageCrop(image)) return true;
            var decodeOptions = new OfficeRasterDecodeOptions { CancellationToken = options.CancellationToken };
            // A metafile kept as vectors is SVG by now, which the raster decoder does not read.
            byte[] cropSource = PdfCore.PdfDocument.IsSvgImage(imageBytes, out _) ? image.Data : imageBytes;
            if (!OfficeRasterImageDecoder.TryDecode(cropSource, decodeOptions, out OfficeRasterImage? raster, out OfficeRasterDecodeInfo decodeInfo) || raster == null) {
                AddConversionWarning(options, "ImageCropDecodeFailed", source, "The picture could not be decoded to preserve crop padding.", RtfConversionAction.Blocked);
                return false;
            }
            double ratioX = raster.Width / layout.WidthTwips!.Value;
            double ratioY = raster.Height / layout.HeightTwips!.Value;
            double width = Math.Ceiling(layout.VisibleWidthTwips!.Value / layout.ScaleX * ratioX);
            double height = Math.Ceiling(layout.VisibleHeightTwips!.Value / layout.ScaleY * ratioY);
            if (width > int.MaxValue || height > int.MaxValue || width * height > decodeOptions.MaxDecodedPixels) {
                AddConversionWarning(options, "ImageCropBudgetExceeded", source, "Picture crop padding exceeds the shared raster pixel limit.", RtfConversionAction.Blocked);
                return false;
            }
            OfficeRasterImage padded = OfficeImageComposer.ComposeRaster((int)width, (int)height, OfficeColor.Transparent,
                new[] { OfficeImageLayer.FromRaster(raster, -(image.CropLeftTwips ?? 0) * ratioX, -(image.CropTopTwips ?? 0) * ratioY, raster.Width, raster.Height) },
                beforeLayers: null, afterLayers: null, fonts: null, cancellationToken: options.CancellationToken);
            using var output = new MemoryStream();
            OfficePngWriter.EncodeTo(padded, output, new OfficePngEncodeOptions(), options.CancellationToken);
            imageBytes = output.ToArray();
            if (decodeInfo.OmittedContent != null)
                options.Report.Add(new PdfCore.PdfConversionWarning("OfficeIMO.Rtf.Pdf", OfficeDiagnosticCodes.ImageSourceSvgPreviewLoss, source,
                    OfficeMetafileSvgConverter.DescribeOmission(decodeInfo.OmittedContent), OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Omission));
            ReportImageSubstitution(options, source, image.Format, "PNG", "Picture crop padding was composed through the shared raster engine.");
            return true;
        } catch (InvalidDataException exception) {
            AddConversionWarning(options, "ImageLayoutInvalid", source, exception.Message, RtfConversionAction.Blocked);
            return false;
        }
    }

    private static bool HasNegativeImageCrop(RtfImage image) => image.CropLeftTwips < 0 || image.CropTopTwips < 0 || image.CropRightTwips < 0 || image.CropBottomTwips < 0;

    private static bool TryGetImagePayload(RtfImage image, RtfPdfExportOptions options, string source, out byte[] imageBytes) {
        imageBytes = Array.Empty<byte>();
        if (!options.Includes(RtfPdfContent.Images)) {
            AddConversionWarning(
                options,
                "ImageSkipped",
                source,
                "An RTF image was skipped because IncludeImages is false.",
                new Dictionary<string, string> {
                    ["Format"] = image.Format.ToString()
                });
            return false;
        }

        if (image.Data.Length == 0) {
            AddConversionWarning(
                options,
                "ImageSkipped",
                source,
                "An RTF image was skipped because it does not contain image data.",
                new Dictionary<string, string> {
                    ["Format"] = image.Format.ToString()
                });
            return false;
        }

        if (image.Format == OfficeImageFormat.Png || image.Format == OfficeImageFormat.Jpeg) {
            if (PdfCore.PdfDocument.TryPrepareImageBytes(image.Data, out imageBytes, out _, out _, out string? damage)) return true;
            AddConversionWarning(options, global::OfficeIMO.OfficeDiagnosticCodes.UnsupportedImage, source, damage ?? "The picture data is damaged.",
                new Dictionary<string, string> { ["Format"] = image.Format.ToString() });
            return false;
        }

        if (image.Format == OfficeImageFormat.Dib && OfficeImagePngConverter.TryConvertDibToPng(image.Data, out imageBytes)) {
            ReportImageSubstitution(options, source, image.Format, "PNG", "The RTF DIB image was converted to PNG through OfficeIMO.Drawing.");
            return true;
        }

        bool isMetafile = image.Format is OfficeImageFormat.Emf or OfficeImageFormat.Wmf;
        if (options.ImageConverter != null) {
            byte[]? converted = options.ImageConverter(image);
            string? reason = null;
            if (converted == null && isMetafile && PdfCore.PdfDocument.TryPrepareImageKeepingSvg(
                    image.Data, options.CancellationToken, out imageBytes, out _, out _)) return true;
            if (converted != null && PdfCore.PdfDocument.TryPrepareImageBytes(
                    converted,
                    out imageBytes,
                    out _,
                    out _,
                    out reason)) {
                ReportImageSubstitution(options, source, image.Format, "PDF raster", "The RTF image was converted by the configured image converter and prepared through OfficeIMO.Drawing.");
                return true;
            }

            AddConversionWarning(
                options,
                "ImageConversionFailed",
                source,
                reason ?? "The configured image converter did not return a raster payload supported by OfficeIMO.Drawing.",
                new Dictionary<string, string> {
                    ["Format"] = image.Format.ToString()
                });
            return false;
        }

        string? metafileReason = null;
        if (isMetafile &&
            PdfCore.PdfDocument.TryPrepareImageKeepingSvg(image.Data, options.CancellationToken, out imageBytes, out _, out metafileReason)) return true;

        AddConversionWarning(
            options,
            global::OfficeIMO.OfficeDiagnosticCodes.UnsupportedImage,
            source,
            metafileReason ?? "Only PNG, JPEG, DIB, EMF and WMF RTF images can be embedded in PDF output.",
            new Dictionary<string, string> {
                ["Format"] = image.Format.ToString()
            });
        return false;
    }

    private static void ReportImageSubstitution(RtfPdfExportOptions options, string source, OfficeImageFormat sourceFormat, string targetFormat, string message) {
        var details = new Dictionary<string, string> {
            ["SourceFormat"] = sourceFormat.ToString(),
            ["TargetFormat"] = targetFormat
        };
        details["RtfAction"] = RtfConversionAction.Substituted.ToString();
        options.Report.Add(new PdfCore.PdfConversionWarning(
            "OfficeIMO.Rtf.Pdf",
            "ImageConverted",
            source,
            message,
            OfficeDiagnosticSeverity.Information,
            details: details));
    }

    private static PdfCore.PdfImageStyle GetImageStyle(RtfImage image, RtfImageLayout layout) {
        var style = new PdfCore.PdfImageStyle { AltText = string.IsNullOrWhiteSpace(image.AltText) ? null : image.AltText };
        double left = (image.CropLeftTwips ?? 0) / layout.WidthTwips!.Value;
        double top = (image.CropTopTwips ?? 0) / layout.HeightTwips!.Value;
        double right = (image.CropRightTwips ?? 0) / layout.WidthTwips!.Value;
        double bottom = (image.CropBottomTwips ?? 0) / layout.HeightTwips!.Value;
        if (HasNegativeImageCrop(image)) return style;
        if (left != 0 || top != 0 || right != 0 || bottom != 0) style.Crop = new global::OfficeIMO.OfficeImageSourceCrop(left, top, right, bottom);
        return style;
    }
}
