using System.Security.Cryptography;

namespace OfficeIMO.IWork.Internal;

/// <summary>Snapshots and bounds the public Pages model before native encoding.</summary>
internal static class IWorkPagesPackageWriter {
    internal static byte[] Write(IWorkPagesDocument document, IWorkPagesSaveOptions limits, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (document.BodyBlocks.Count == 0) throw new InvalidOperationException("A native Pages document requires at least one body block.");
        int pageTextParagraphs = (document.Header != null ? 1 : 0) + (document.Footer != null ? 1 : 0);
        if ((long)document.BodyBlocks.Count + pageTextParagraphs > limits.MaxParagraphs)
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxParagraphs", limits.MaxParagraphs, message: "The native Pages paragraph limit was exceeded.");
        IWorkPagesBodyBlock[] blocks = document.BodyBlocks.ToArray();
        long runs = 0, characters = 0, tabs = 0, tables = 0, cells = 0;
        long images = 0, encodedImageBytes = 0, decodedImageBytes = 0;
        var numberedLists = new Dictionary<IWorkPagesNumberedList, uint>();
        var model = new IWorkProtoWriter(limits.MaxPackageBytes, cancellationToken)
            .Float(1, (float)document.PageSize.WidthPoints).Float(2, (float)document.PageSize.HeightPoints)
            .Float(3, document.LeftMarginPoints).Float(4, document.RightMarginPoints)
            .Float(5, document.TopMarginPoints).Float(6, document.BottomMarginPoints);
        foreach (var pageText in new[] { (document.Header, document.HeaderDistancePoints, 10),
                                        (document.Footer, document.FooterDistancePoints, 11) }) {
            cancellationToken.ThrowIfCancellationRequested();
            if (pageText.Item1 is not { } run) continue;
            runs++; characters += run.Text.Length;
            if (runs > limits.MaxTextRuns) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextRuns", limits.MaxTextRuns, message: "The native Pages character-run limit was exceeded.");
            if (characters > limits.MaxTextCharacters) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextCharacters", limits.MaxTextCharacters, message: "The native Pages text-character limit was exceeded.");
            model.Message(pageText.Item3, new IWorkProtoWriter(limits.MaxPackageBytes, cancellationToken)
                .String(1, run.Text).String(2, run.FontFamily).Float(3, run.FontSizePoints).String(4, run.Color.ToRgbHex())
                .Bool(5, run.Bold).Bool(6, run.Italic).Bool(7, run.Underline).Bool(8, run.Strikethrough)
                .Float(9, pageText.Item2));
        }
        foreach (IWorkPagesBodyBlock block in blocks) {
            cancellationToken.ThrowIfCancellationRequested();
            if (block is IWorkPagesImage image) {
                if (++images > limits.MaxImages) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxImages", limits.MaxImages, message: "The native Pages image limit was exceeded.");
                encodedImageBytes = checked(encodedImageBytes + image.Length);
                decodedImageBytes = checked(decodedImageBytes + image.Data.DecodedBytes);
                if (encodedImageBytes > limits.MaxEncodedImageBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxEncodedImageBytes", limits.MaxEncodedImageBytes, message: "The native Pages encoded-image limit was exceeded.");
                if (decodedImageBytes > limits.MaxDecodedImageBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxDecodedImageBytes", limits.MaxDecodedImageBytes, message: "The native Pages decoded-image limit was exceeded.");
                characters += 2L + (image.AltText?.Length ?? 0);
                if (++runs > limits.MaxTextRuns) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextRuns", limits.MaxTextRuns, message: "The native Pages character-run limit was exceeded.");
                if (characters > limits.MaxTextCharacters) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextCharacters", limits.MaxTextCharacters, message: "The native Pages text-character limit was exceeded.");
                var imageSignature = new IWorkProtoWriter(limits.MaxPackageBytes, cancellationToken)
                    .Bytes(1, image.Data.ContentHash).Float(2, (float)image.Geometry.WidthPoints).Float(3, (float)image.Geometry.HeightPoints);
                if (image.AltText != null) imageSignature.String(4, image.AltText);
                model.Message(9, imageSignature); continue;
            }
            if (block is IWorkPagesTable table) {
                if (++tables > limits.MaxTables) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTables", limits.MaxTables, message: "The native Pages table limit was exceeded.");
                cells += (long)table.RowCount * table.ColumnCount;
                if (cells > limits.MaxTableCells) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTableCells", limits.MaxTableCells, message: "The native Pages table-cell limit was exceeded.");
                characters += table.Name.Length + 2; // Attachment marker and paragraph terminator.
                if (++runs > limits.MaxTextRuns) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextRuns", limits.MaxTextRuns, message: "The native Pages character-run limit was exceeded.");
                foreach (IWorkTableCell cell in table.Cells) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (cell.Kind == IWorkCellKind.Text) characters += ((string)cell.Value!).Length;
                    if (characters > limits.MaxTextCharacters) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextCharacters", limits.MaxTextCharacters, message: "The native Pages text-character limit was exceeded.");
                }
                if (characters > limits.MaxTextCharacters) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextCharacters", limits.MaxTextCharacters, message: "The native Pages text-character limit was exceeded.");
                model.Message(8, table.Data.ModelFields(limits.MaxPackageBytes, cancellationToken));
                continue;
            }
            var paragraph = (IWorkPagesParagraphData)block;
            runs += paragraph.Runs.Count;
            characters += (long)paragraph.Text.Length + 1;
            tabs += paragraph.Layout.TabStops.Count;
            if (runs > limits.MaxTextRuns) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextRuns", limits.MaxTextRuns, message: "The native Pages character-run limit was exceeded.");
            if (characters > limits.MaxTextCharacters) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextCharacters", limits.MaxTextCharacters, message: "The native Pages text-character limit was exceeded.");
            if (tabs > limits.MaxTabStops) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTabStops", limits.MaxTabStops, message: "The native Pages custom-tab limit was exceeded.");
            var data = new IWorkProtoWriter(limits.MaxPackageBytes, cancellationToken);
            foreach (IWorkTextRunData run in paragraph.Runs) {
                cancellationToken.ThrowIfCancellationRequested();
                data.Message(1, new IWorkProtoWriter(limits.MaxPackageBytes, cancellationToken)
                    .String(1, run.Text).String(2, run.FontFamily).Float(3, run.FontSizePoints).String(4, run.Color.ToRgbHex())
                    .Bool(5, run.Bold).Bool(6, run.Italic).Bool(7, run.Underline).Bool(8, run.Strikethrough));
            }
            if (paragraph.NumberedList is { } numberedList) {
                if (!numberedLists.TryGetValue(numberedList, out uint listIndex)) {
                    if (numberedLists.Count >= limits.MaxNumberedLists)
                        throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxNumberedLists", limits.MaxNumberedLists, message: "The native Pages numbered-list limit was exceeded.");
                    listIndex = checked((uint)numberedLists.Count + 1); numberedLists.Add(numberedList, listIndex);
                }
                var numbering = new IWorkProtoWriter(limits.MaxPackageBytes, cancellationToken)
                    .UInt(1, listIndex).UInt(2, (uint)paragraph.ListLevel).UInt(3, (uint)paragraph.ListNumber!.Value);
                if (paragraph.ListRestartNumber.HasValue) numbering.UInt(4, (uint)paragraph.ListRestartNumber.Value);
                // Existing homogeneous lists already encode their marker font in the runs.
                // Preserve those bytes while distinguishing independently styled markers.
                if (paragraph.Runs.Any(run => !string.Equals(run.FontFamily, numberedList.FontFamily, StringComparison.Ordinal)))
                    numbering.String(5, numberedList.FontFamily);
                // Mixed sizes leave the paragraph default (and its em indent) independent of the runs.
                if (paragraph.Runs.Any(run => run.FontSizePoints != numberedList.FontSizePoints))
                    numbering.Float(6, numberedList.FontSizePoints);
                // Period is the original default; retain its identity while distinguishing other punctuation.
                if (numberedList.MarkerStyle != IWorkDecimalListMarkerStyle.Period)
                    numbering.UInt(7, (uint)numberedList.MarkerStyle);
                data.Message(3, numbering);
            }
            if (paragraph.Layout.HasCustomProperties) {
                var layout = new IWorkProtoWriter(limits.MaxPackageBytes, cancellationToken)
                    .Float(1, paragraph.Layout.LineSpacingMultiplier).Float(2, paragraph.Layout.SpaceBeforePoints)
                    .Float(3, paragraph.Layout.SpaceAfterPoints);
                foreach (IWorkTabStop stop in paragraph.Layout.TabStops) {
                    cancellationToken.ThrowIfCancellationRequested();
                    layout.Message(4, new IWorkProtoWriter(limits.MaxPackageBytes, cancellationToken)
                        .Float(1, (float)stop.PositionPoints).UInt(2, (uint)stop.Alignment));
                }
                data.Message(2, layout);
            }
            model.Message(7, data);
        }
        using var sha = SHA256.Create();
        var builder = new IWorkPagesArchiveBuilder(limits.MaxPackageBytes, cancellationToken, sha.ComputeHash(model.ToArray()));
        var archives = builder.Build(document, blocks);
        return IWorkNativePackageWriter.Write(archives.Document, archives.Metadata, builder.DocumentIdentifier,
            limits.MaxPackageBytes, cancellationToken, builder.ImageResources);
    }
}
