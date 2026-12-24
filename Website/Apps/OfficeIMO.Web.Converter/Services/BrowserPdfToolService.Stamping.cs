using System.Globalization;
using OfficeIMO.Pdf;
using OfficeIMO.Web.Converter.Models;

namespace OfficeIMO.Web.Converter.Services;

internal sealed partial class BrowserPdfToolService {
    /// <summary>Distance of page numbers from the page edge, in points.</summary>
    private const double PageNumberMargin = 28D;

    /// <summary>Smallest text these tools write, in points.</summary>
    private const double SmallestText = 6D;

    private static PdfToolExecution ImagesToPdf(PdfToolRequest request, PdfImagePageSettings settings) {
        var options = new ImagePdfExportOptions {
            FixedPageSize = settings.Paper switch {
                "a4" => OfficePageSizes.A4,
                "letter" => OfficePageSizes.Letter,
                "image" => null,
                _ => throw new ArgumentException("Choose A4, Letter or the image's own size.", nameof(settings))
            },
            Margin = OfficeLength.Points(settings.Margin switch {
                "none" => 0D,
                "small" => 18D,
                "large" => 54D,
                _ => throw new ArgumentException("Choose no, a small or a large margin.", nameof(settings))
            }),
            MaxEncodedImageBytes = BrowserPdfPolicy.MaxInputBytes,
            MaxOutputBytes = BrowserPdfPolicy.MaxOutputBytes
        };
        foreach (SelectedDocument file in request.Files) {
            if (!OfficeImageReader.TryIdentifyByContent(file.Bytes, file.Name, out _)) {
                throw new InvalidDataException($"{file.Name} isn't a picture this tool can read. Use JPEG, PNG, WebP, GIF, BMP or TIFF.");
            }
        }
        using PdfDocument document = request.Files.Select(static file => new PdfImageDocumentSource(file.Bytes, file.Name)).ToPdf(options);
        byte[] bytes = document.ToBytes();
        int pages = document.Inspect().PageCount;
        string name = request.Files.Count == 1 ? Path.GetFileNameWithoutExtension(request.Files[0].Name) + ".pdf" : "images.pdf";
        return new PdfToolExecution(
            PdfArtifact(bytes, name),
            request.Files.Count == 1 ? "The image is on its own page." : $"{request.Files.Count} images, in the order you listed them.",
            pages,
            [],
            new Dictionary<string, string>(StringComparer.Ordinal) {
                ["images"] = request.Files.Count.ToString(CultureInfo.InvariantCulture),
                ["paper"] = settings.Paper,
                ["margin"] = settings.Margin
            });
    }

    private static PdfToolExecution AddPageNumbers(PdfToolRequest request, PdfPageNumberSettings settings) {
        if (!settings.Pattern.Contains("{n}", StringComparison.Ordinal)) {
            throw new ArgumentException("Your own wording needs {n} where the page number goes, for example “Page {n} of {total}”.", nameof(settings));
        }
        if (settings.FontSize is < 6 or > 36) throw new ArgumentException("Choose a text size from 6 to 36.", nameof(settings));
        string[] position = settings.Position.Split('-');
        OfficeAlignment alignment = position.Length == 2
            ? position[1] switch { "left" => OfficeAlignment.Left, "center" => OfficeAlignment.Center, "right" => OfficeAlignment.Right, _ => throw UnknownPosition() }
            : throw UnknownPosition();
        bool top = position[0] switch { "top" => true, "bottom" => false, _ => throw UnknownPosition() };

        SelectedDocument file = request.Files[0];
        using PdfDocument document = OpenForStamping(file);
        int pages = document.Inspect().PageCount;
        if (settings.SkipFirstPage && pages == 1) throw new ArgumentException("This PDF has one page, so skipping the first page leaves nothing to number.", nameof(settings));
        string total = (settings.Start + pages - 1).ToString(CultureInfo.InvariantCulture);
        PdfCreateOptions fonts = StampFonts();
        // Every page gets the size that fits the longest wording, so numbers on equally wide pages look the same.
        double perPoint = LineWidthPerPoint(settings.Pattern.Replace("{total}", total, StringComparison.Ordinal).Replace("{n}", total, StringComparison.Ordinal), null, fonts);
        double smallest = settings.FontSize;
        document.Stamp.Content((canvas, page) => {
            if (settings.SkipFirstPage && page.PageNumber == 1) return;
            string text = settings.Pattern
                .Replace("{total}", total, StringComparison.Ordinal)
                .Replace("{n}", (settings.Start + page.PageNumber - 1).ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal);
            double width = page.Width.ToPoints(), pageHeight = page.Height.ToPoints();
            double margin = Math.Min(PageNumberMargin, Math.Min(width, pageHeight) / 10D);
            double size = Math.Min(settings.FontSize, (width - 2D * margin) * 0.98D / perPoint);
            if (size < SmallestText) throw new ArgumentException("The wording is too long to fit on one line of the page. Use a shorter one.", nameof(settings));
            smallest = Math.Min(smallest, size);
            double height = size * 1.6D;
            canvas.Text(text, OfficeLength.Points(margin), OfficeLength.Points(top ? margin : pageHeight - margin - height),
                OfficeLength.Points(width - 2D * margin), OfficeLength.Points(height),
                fontSize: OfficeLength.Points(size), alignment: alignment);
        }, new PdfCanvasStampOptions { RenderingOptions = fonts });
        int numbered = settings.SkipFirstPage ? pages - 1 : pages;
        return new PdfToolExecution(
            PdfArtifact(document.ToBytes(), OutputName(file, "numbered")),
            (numbered == pages ? (pages == 1 ? "The page has its number." : $"All {pages} pages have a number.") : "Every page after the first has a number.")
                + (smallest < settings.FontSize ? $" The text is smaller than you chose ({smallest.ToString("0.#", CultureInfo.InvariantCulture)} pt), so that it fits on one line." : string.Empty),
            pages,
            [],
            new Dictionary<string, string>(StringComparer.Ordinal) {
                ["position"] = settings.Position,
                ["numberedPages"] = numbered.ToString(CultureInfo.InvariantCulture),
                ["firstNumber"] = settings.Start.ToString(CultureInfo.InvariantCulture)
            });
    }

    private static PdfToolExecution AddWatermark(PdfToolRequest request, PdfWatermarkSettings settings) {
        if (settings.Picture is null && settings.Text.Length == 0) throw new InvalidOperationException("Type the words for the watermark.");
        if (settings.Text.Length > 120) throw new ArgumentException("Keep the watermark to 120 characters.", nameof(settings));
        if (settings.Opacity is < 5 or > 100) throw new ArgumentException("Choose a strength from 5 to 100 percent.", nameof(settings));
        double share = settings.Size switch { "small" => 0.4D, "medium" => 0.65D, "large" => 0.9D, _ => throw new ArgumentException("Choose a small, medium or large watermark.", nameof(settings)) };
        SelectedDocument file = request.Files[0];
        using PdfDocument document = OpenForStamping(file);
        PdfDocumentInfo info = document.Inspect();
        OfficePageSelector pages = OfficePageSelector.Parse(settings.PageSelection);
        int[] targets = pages.Resolve(info.PageCount).Distinct().ToArray();
        // One watermark serves all chosen pages, so it has to fit the smallest of them.
        PdfPageInteractionMap[] sizes = targets.Select(number => info.Pages[number - 1])
            .DistinctBy(static page => (page.Width, page.Height, page.RotationDegrees))
            .Select(page => document.GetEditingInteractions(page.PageNumber)).ToArray();
        double pageWidth = sizes.Min(static page => page.Width), pageHeight = sizes.Min(static page => page.Height);
        bool diagonal = settings.Direction == "diagonal";
        // Turned by 45 degrees, a box takes up (width + height) / √2 both ways.
        double longestDiagonal = 0.95D * Math.Min(pageWidth, pageHeight) * Math.Sqrt(2D);
        double width = pageWidth * share, height = pageHeight * share;
        PdfCreateOptions fonts = StampFonts();
        var options = new PdfWatermarkOptions {
            TargetPages = pages,
            Opacity = settings.Opacity / 100D,
            BehindContent = settings.BehindContent,
            Rotation = diagonal ? -45D : 0D,
            RenderingOptions = fonts
        };
        if (settings.Picture is { } picture) {
            if (!OfficeImageReader.TryIdentifyByContent(picture, null, out OfficeImageInfo image) || image.Width <= 0 || image.Height <= 0) {
                throw new InvalidDataException("The watermark picture can't be read. Use a PNG or JPEG file.");
            }
            double scale = Math.Min(width / image.Width, height / image.Height);
            if (diagonal) scale = Math.Min(scale, longestDiagonal / (image.Width + image.Height));
            options.ImageBytes = picture;
            options.Width = OfficeLength.Points(image.Width * scale);
            options.Height = OfficeLength.Points(image.Height * scale);
        } else {
            // One line as wide as the chosen share of the page, but never so tall that a short word fills it.
            if (diagonal) width = Math.Min(width, longestDiagonal);
            double perPoint = LineWidthPerPoint(settings.Text, options.Font, fonts);
            double size = Math.Min(width * 0.96D / perPoint, height * 0.25D);
            if (diagonal) size = Math.Min(size, longestDiagonal / (perPoint + 1D));
            if (size < SmallestText) throw new ArgumentException("The words are too long for a watermark of this size. Choose a larger size or fewer words.", nameof(settings));
            options.Text = settings.Text;
            options.FontSize = OfficeLength.Points(size);
            options.Width = OfficeLength.Points(width);
            options.Height = OfficeLength.Points(size * 1.5D);
            options.Color = settings.Color switch {
                "gray" => OfficeColor.FromRgb(90, 98, 110),
                "red" => OfficeColor.FromRgb(200, 30, 30),
                "blue" => OfficeColor.FromRgb(30, 80, 190),
                _ => throw new ArgumentException("Choose gray, red or blue.", nameof(settings))
            };
        }
        document.Stamp.Watermark(options);
        return new PdfToolExecution(
            PdfArtifact(document.ToBytes(), OutputName(file, "watermarked")),
            targets.Length == info.PageCount ? (info.PageCount == 1 ? "It is on the page." : $"It is on all {info.PageCount} pages.") : $"It is on {targets.Length} of {info.PageCount} pages.",
            info.PageCount,
            [],
            new Dictionary<string, string>(StringComparer.Ordinal) {
                ["kind"] = settings.Picture is null ? "text" : "picture",
                ["pages"] = targets.Length.ToString(CultureInfo.InvariantCulture),
                ["opacityPercent"] = settings.Opacity.ToString(CultureInfo.InvariantCulture)
            });
    }

    private static PdfToolExecution PlaceSignature(PdfToolRequest request, PdfSignatureSettings settings) {
        if (settings.Placements.Count == 0) throw new InvalidOperationException("Put the signature on a page first.");
        SelectedDocument file = request.Files[0];
        using PdfDocument document = OpenForStamping(file);
        int pages = document.Inspect().PageCount;
        foreach (PdfPagePlacement place in settings.Placements) {
            if (place.Page < 1 || place.Page > pages) throw new ArgumentException($"This PDF has no page {place.Page}.", nameof(settings));
            if (!(place.X >= 0D && place.Y >= 0D && place.Width > 0D && place.Height > 0D && place.X + place.Width <= 1.0001D && place.Y + place.Height <= 1.0001D)) {
                throw new ArgumentException("The signature has to stay on the page.", nameof(settings));
            }
        }
        int[] targets = settings.Placements.Select(static place => place.Page).Distinct().Order().ToArray();
        document.Stamp.Content((canvas, page) => {
            double width = page.Width.ToPoints(), height = page.Height.ToPoints();
            foreach (PdfPagePlacement place in settings.Placements.Where(place => place.Page == page.PageNumber)) {
                canvas.Image(settings.Picture, OfficeLength.Points(place.X * width), OfficeLength.Points(place.Y * height),
                    OfficeLength.Points(place.Width * width), OfficeLength.Points(place.Height * height), altText: "Signature");
            }
        }, new PdfCanvasStampOptions {
            TargetPages = OfficePageSelector.Parse(string.Join(',', targets.Select(static page => page.ToString(CultureInfo.InvariantCulture)))),
            RenderingOptions = StampFonts()
        });
        return new PdfToolExecution(
            PdfArtifact(document.ToBytes(), OutputName(file, "signed")),
            (targets.Length == 1 ? $"It is on page {targets[0]}." : $"It is on {targets.Length} pages.") + " This is a picture of a signature, not a certificate signature.",
            pages,
            [],
            new Dictionary<string, string>(StringComparer.Ordinal) {
                ["signaturePages"] = string.Join(',', targets.Select(static page => page.ToString(CultureInfo.InvariantCulture))),
                ["certificateSignature"] = bool.FalseString
            });
    }

    /// <summary>Opens a PDF whose pages will change. Writing on the pages of a signed PDF would break its signature, so that stops here.</summary>
    private static PdfDocument OpenForStamping(SelectedDocument file) {
        PdfDocument document = Open(file);
        PdfMutationPlan plan = document.PlanMutation(PdfMutationOperation.ModifyPageContent);
        if (plan.CanExecute) return document;
        document.Dispose();
        throw new NotSupportedException(plan.Preflight.Probe.HasSignatures
            ? "This PDF has a digital signature. Writing on its pages would break the signature, so nothing was changed."
            : "This PDF doesn't allow its pages to be changed. " + plan.Summary);
    }

    /// <summary>Width of the text on one line for each point of its size.</summary>
    private static double LineWidthPerPoint(string text, PdfStandardFont? font, PdfCreateOptions fonts) {
        const double probe = 20D;
        var style = new PdfCanvasTextBoxStyle { Font = font, FontSize = OfficeLength.Points(probe) };
        double width = style.MeasureLine(new PdfTextRun(text, standardFont: font, fontSize: OfficeLength.Points(probe)), fonts)?.Advance ?? probe * text.Length * 0.6D;
        return Math.Max(width, 1D) / probe;
    }

    private static PdfCreateOptions StampFonts() {
        PdfCreateOptions options = BrowserPortablePdfProfile.CreateOptions(BrowserPdfProfileCatalog.Faithful);
        options.TaggedStructureMode = PdfTaggedStructureMode.None;
        return options;
    }

    private static ArgumentException UnknownPosition() => new("Choose one of the six positions at the top or bottom of the page.");
}
