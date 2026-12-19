using System.Security.Cryptography;

namespace OfficeIMO.IWork.Internal;

/// <summary>Encodes native archives and deterministic stored ZIP entries through the shared Core ZIP owner.</summary>
internal static class IWorkKeynotePackageWriter {
    internal static byte[] Write(IWorkKeynoteDocument document, IWorkKeynoteSaveOptions limits, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (document.Slides.Count == 0) throw new InvalidOperationException("A native Keynote presentation requires at least one slide.");
        if (document.Slides.Count > limits.MaxSlides) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxSlides", limits.MaxSlides, message: "The native Keynote slide limit was exceeded.");
        IWorkKeynoteSlideBuilder[] input = document.Slides.ToArray();
        var slides = new List<(IWorkKeynoteSlideBuilder Slide, IWorkKeynoteCreationDrawable[] Drawables)>(input.Length);
        long totalBoxes = 0, totalCharacters = 0, totalRuns = 0;
        long totalImages = 0, encodedImageBytes = 0, decodedImageBytes = 0;
        long totalTables = 0, totalTableCells = 0;
        foreach (IWorkKeynoteSlideBuilder slide in input) {
            cancellationToken.ThrowIfCancellationRequested();
            totalBoxes += slide.TextBoxes.Count;
            if (totalBoxes > limits.MaxTextBoxes) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextBoxes", limits.MaxTextBoxes, message: "The native Keynote text-box limit was exceeded.");
            IWorkKeynoteCreationDrawable[] drawables = slide.Drawables.ToArray();
            foreach (IWorkKeynoteTextBox box in drawables.OfType<IWorkKeynoteTextBox>()) {
                cancellationToken.ThrowIfCancellationRequested();
                totalRuns += box.Runs.Count;
                if (totalRuns > limits.MaxTextRuns) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextRuns", limits.MaxTextRuns, message: "The native Keynote character-run limit was exceeded.");
                totalCharacters += box.Text.Length;
                if (totalCharacters > limits.MaxTextCharacters) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextCharacters", limits.MaxTextCharacters, message: "The native Keynote text-character limit was exceeded.");
            }
            foreach (IWorkKeynoteImage image in drawables.OfType<IWorkKeynoteImage>()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (++totalImages > limits.MaxImages) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxImages", limits.MaxImages, message: "The native Keynote image limit was exceeded.");
                encodedImageBytes = checked(encodedImageBytes + image.Length);
                decodedImageBytes = checked(decodedImageBytes + image.DecodedBytes);
                if (encodedImageBytes > limits.MaxEncodedImageBytes)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxEncodedImageBytes", limits.MaxEncodedImageBytes, message: "The native Keynote encoded-image limit was exceeded.");
                if (decodedImageBytes > limits.MaxDecodedImageBytes)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxDecodedImageBytes", limits.MaxDecodedImageBytes, message: "The native Keynote decoded-image limit was exceeded.");
                if (encodedImageBytes > limits.MaxPackageBytes)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxPackageBytes", limits.MaxPackageBytes, message: "The native Keynote package limit was exceeded by image payloads.");
            }
            foreach (IWorkKeynoteTable table in drawables.OfType<IWorkKeynoteTable>()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (++totalTables > limits.MaxTables) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTables", limits.MaxTables, message: "The native Keynote table limit was exceeded.");
                totalTableCells += (long)table.RowCount * table.ColumnCount;
                if (totalTableCells > limits.MaxTableCells) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTableCells", limits.MaxTableCells, message: "The native Keynote table-cell limit was exceeded.");
                totalCharacters += table.Name.Length;
                foreach (IWorkTableCell cell in table.Cells) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (cell.Kind == IWorkCellKind.Text) totalCharacters += ((string)cell.Value!).Length;
                    if (totalCharacters > limits.MaxTextCharacters) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextCharacters", limits.MaxTextCharacters, message: "The native Keynote text-character limit was exceeded.");
                }
                if (totalCharacters > limits.MaxTextCharacters) throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxTextCharacters", limits.MaxTextCharacters, message: "The native Keynote text-character limit was exceeded.");
            }
            slides.Add((slide, drawables));
        }
        byte[] hash = ModelHash(document.SlideSize, slides, limits, cancellationToken);
        var builder = new IWorkKeynoteArchiveBuilder(limits, cancellationToken, hash);
        var archives = builder.Build(document.SlideSize, slides);
        return IWorkNativePackageWriter.Write(archives.Document, archives.Metadata, builder.DocumentIdentifier,
            limits.MaxPackageBytes, cancellationToken, builder.ImageResources);
    }

    private static byte[] ModelHash(IWorkCanvasSize size,
        IEnumerable<(IWorkKeynoteSlideBuilder Slide, IWorkKeynoteCreationDrawable[] Drawables)> slides,
        IWorkKeynoteSaveOptions limits, CancellationToken cancellationToken) {
        IWorkProtoWriter P() => new(limits.MaxPackageBytes, cancellationToken);
        var input = P().Float(1, (float)size.WidthPoints).Float(2, (float)size.HeightPoints);
        foreach (var slide in slides) {
            var row = P().String(1, slide.Slide.BackgroundColor.ToRgbHex());
            bool hasMixedDrawables = slide.Drawables.Any(drawable => drawable is not IWorkKeynoteTextBox);
            foreach (IWorkKeynoteCreationDrawable drawable in slide.Drawables) {
                cancellationToken.ThrowIfCancellationRequested();
                if (drawable is IWorkKeynoteImage image) {
                    var data = P().Bytes(1, image.ContentHash).Float(2, (float)image.Geometry.LeftPoints)
                        .Float(3, (float)image.Geometry.TopPoints).Float(4, (float)image.Geometry.WidthPoints)
                        .Float(5, (float)image.Geometry.HeightPoints);
                    if (image.AltText != null) data.String(6, image.AltText);
                    row.Message(3, P().Message(2, data));
                    continue;
                }
                if (drawable is IWorkKeynoteTable table) {
                    var data = table.Data.ModelFields(limits.MaxPackageBytes, cancellationToken);
                    row.Message(3, P().Message(3, data));
                    continue;
                }
                var box = (IWorkKeynoteTextBox)drawable;
                var textBox = P().String(1, box.Text).String(2, box.FontFamily).Float(3, box.FontSizePoints).String(4, box.Color.ToRgbHex())
                    .Float(5, (float)box.Geometry.LeftPoints).Float(6, (float)box.Geometry.TopPoints)
                    .Float(7, (float)box.Geometry.WidthPoints).Float(8, (float)box.Geometry.HeightPoints);
                if (box.Runs.Count > 1 || box.Runs[0].HasDecoration) {
                    foreach (IWorkTextRunData run in box.Runs) {
                        textBox.Message(9, P().String(1, run.Text).String(2, run.FontFamily).Float(3, run.FontSizePoints)
                            .String(4, run.Color.ToRgbHex()).Bool(5, run.Bold).Bool(6, run.Italic).Bool(7, run.Underline).Bool(8, run.Strikethrough));
                    }
                }
                // Keep the established text-only hash and native bytes unchanged.
                if (hasMixedDrawables) row.Message(3, P().Message(1, textBox));
                else row.Message(2, textBox);
            }
            input.Message(3, row);
        }
        using var sha = SHA256.Create();
        return sha.ComputeHash(input.ToArray());
    }

}
