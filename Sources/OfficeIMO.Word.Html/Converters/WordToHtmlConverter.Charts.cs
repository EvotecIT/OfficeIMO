using AngleSharp.Dom;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using System.Globalization;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private static bool HasExtendedChart(OfficeXmlNode element) =>
            element.DescendantElements().Any(child => child.LocalName == "chart" &&
                child.NamespaceUri == "http://schemas.microsoft.com/office/drawing/2014/chartex" &&
                !WordConverterNodes.DrawingOwnsChart(child.Ancestor(WordXml.W, "drawing")));

        private static IElement? CreateChartImage(IDocument owner, WordChart chart,
            WordHtmlExportOptions options, ref long embeddedImageBytes) {
            if (!chart.TryGetOfficeSnapshot(out var snapshot)) {
                AddExportDiagnostic(options, OfficeDiagnosticCodes.UnsupportedChart,
                    "A Word chart was omitted because its complete cached data and appearance cannot be projected.",
                    OfficeConversionLossKind.Omission);
                return null;
            }

            var image = CreateDrawingImage(owner, () => {
                OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false, Culture = options.Culture });
                if (OfficeDrawingQualityAnalyzer.Analyze(drawing).HasIssues) {
                    AddExportDiagnostic(options, OfficeDiagnosticCodes.ChartApproximation,
                        "A Word chart was rendered with shared drawing quality warnings.", OfficeConversionLossKind.Approximation);
                }
                return drawing;
            }, options, ref embeddedImageBytes, "chart", "WordChart");
            if (image == null) {
                AddExportDiagnostic(options, OfficeDiagnosticCodes.UnsupportedChart, "A Word chart could not be rendered as an HTML image.",
                    OfficeConversionLossKind.Omission);
                return null;
            }
            string alternativeText = !string.IsNullOrWhiteSpace(chart.AltText) ? chart.AltText! :
                string.IsNullOrWhiteSpace(snapshot.Title) ? "Word chart" : snapshot.Title!;
            SetOutputAttribute(image, "alt", alternativeText, "WordChart:alt");
            SetOutputAttribute(image, "width", Math.Round(snapshot.Width.ToPoints() * 96D / 72D).ToString(CultureInfo.InvariantCulture), "WordChart:width");
            SetOutputAttribute(image, "height", Math.Round(snapshot.Height.ToPoints() * 96D / 72D).ToString(CultureInfo.InvariantCulture), "WordChart:height");
            AddExportDiagnostic(options, OfficeDiagnosticCodes.ChartFlattened,
                "A Word chart is represented by a static SVG image; its editable data and native layout are not preserved in HTML.",
                OfficeConversionLossKind.Approximation);
            return image;
        }

        /// <summary>
        /// A drawing as an SVG image with a base64 data URI, within the embedded-image and output budgets. Null when the
        /// drawing cannot be rendered; a breached budget raises the export limit.
        /// </summary>
        private static IElement? CreateDrawingImage(IDocument owner, Func<OfficeDrawing> render, WordHtmlExportOptions options,
            ref long embeddedImageBytes, string subject, string source) {
            const string prefix = "data:image/svg+xml;base64,";
            long remainingImages = options.MaxTotalEmbeddedImageBytes - embeddedImageBytes;
            long outputBytes = Math.Max(0, (GetRemainingOutputCharacters(owner) - prefix.Length) / 4L) * 3L;
            long maximumBytes = Math.Min(options.MaxEmbeddedImageBytes, Math.Min(remainingImages, outputBytes));
            string limitCode = maximumBytes == outputBytes ? "word-html-output-limit-exceeded" :
                maximumBytes == remainingImages ? "word-image-total-size-limit-exceeded" : "word-image-size-limit-exceeded";
            if (maximumBytes < 1) {
                long limit = limitCode == "word-html-output-limit-exceeded" ? options.MaxOutputCharacters :
                    limitCode == "word-image-total-size-limit-exceeded" ? options.MaxTotalEmbeddedImageBytes : options.MaxEmbeddedImageBytes;
                long actual = limitCode == "word-html-output-limit-exceeded"
                    ? SaturatingAdd(options.MaxOutputCharacters - GetRemainingOutputCharacters(owner), prefix.Length + 4L)
                    : limitCode == "word-image-total-size-limit-exceeded" ? SaturatingAdd(embeddedImageBytes, 1L) : 1L;
                ThrowExportLimitExceeded(options, limitCode, $"A rendered {subject} cannot fit within the configured HTML export limits.", source, actual, limit);
            }
            byte[] bytes;
            try {
                bytes = OfficeDrawingSvgExporter.ToSvgBytes(render(), 1D, OfficeSvgSizeUnit.Point,
                    null, null, maximumBytes, System.Threading.CancellationToken.None);
            } catch (OfficeLimitExceededException ex) when (ex.Owner == OfficeLimitOwners.ImageExportBatch) {
                long actual = ex.Actual ?? maximumBytes;
                long limit = options.MaxEmbeddedImageBytes;
                if (limitCode == "word-image-total-size-limit-exceeded") {
                    actual = SaturatingAdd(embeddedImageBytes, actual);
                    limit = options.MaxTotalEmbeddedImageBytes;
                } else if (limitCode == "word-html-output-limit-exceeded") {
                    long encoded = actual > (long.MaxValue / 4L) * 3L ? long.MaxValue : ((actual + 2L) / 3L) * 4L;
                    actual = SaturatingAdd(options.MaxOutputCharacters - GetRemainingOutputCharacters(owner), SaturatingAdd(prefix.Length, encoded));
                    limit = options.MaxOutputCharacters;
                }
                ThrowExportLimitExceeded(options, limitCode, $"A rendered {subject} exceeds the configured HTML export limits.",
                    source, actual, limit);
                throw;
            } catch (Exception ex) when (ex is ArgumentException || ex is InvalidOperationException || ex is OfficeLimitExceededException { Owner: OfficeLimitOwners.ImageExport or OfficeLimitOwners.ImageExportBatch } || ex is NotSupportedException) {
                return null;
            }

            if (bytes.LongLength > options.MaxEmbeddedImageBytes)
                ThrowExportLimitExceeded(options, "word-image-size-limit-exceeded", $"A rendered {subject} exceeds the per-image HTML export limit.",
                    source, bytes.LongLength, options.MaxEmbeddedImageBytes);
            if (bytes.LongLength > options.MaxTotalEmbeddedImageBytes - embeddedImageBytes)
                ThrowExportLimitExceeded(options, "word-image-total-size-limit-exceeded", "Rendered drawings and embedded images exceed the aggregate HTML export limit.",
                    source, SaturatingAdd(embeddedImageBytes, bytes.LongLength), options.MaxTotalEmbeddedImageBytes);

            long characters = prefix.Length + ((bytes.LongLength + 2L) / 3L) * 4L;
            ReserveOutputCharacters(owner, characters, $"A rendered {subject} exceeds the HTML output-character limit.", source + ":src");
            var image = CreateOutputElement(owner, "img");
            SetOutputAttributeAfterValueReservation(owner, image, "src", Base64DataUri(prefix, bytes), source + ":src");
            embeddedImageBytes += bytes.LongLength;
            return image;
        }
    }
}
