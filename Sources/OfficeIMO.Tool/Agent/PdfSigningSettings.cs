using System.Globalization;
using OfficeIMO.Pdf;

namespace OfficeIMO.Tool.Agent;

/// <summary>A certificate signature. The certificate's password comes from an environment variable.</summary>
internal sealed class PdfSigningSettings {
    private const double Width = 200, Height = 64, Margin = 36;
    private const long MaximumImageBytes = 20L * 1024 * 1024;

    internal string Certificate { get; init; } = string.Empty;
    internal string? CertificatePasswordEnvironmentVariable { get; init; }
    internal string? Reason { get; init; }
    internal string? Location { get; init; }
    internal string? Page { get; init; }
    internal string? Position { get; init; }
    internal string? Image { get; init; }
    internal string? TimestampServer { get; init; }

    /// <summary>A signature shows on a page as soon as the caller says anything about how it looks.</summary>
    internal bool Visible => Page is not null || Position is not null || Image is not null;

    internal void Validate() {
        if (Reason is { Length: > PdfEditText.MaximumLength } || Location is { Length: > PdfEditText.MaximumLength })
            throw new AgentUsageException("The reason and location of a signature can have at most 200 characters.");
        if (Visible) {
            _ = PageNumber(int.MaxValue);
            _ = Corner(double.MaxValue, double.MaxValue);
        }
    }

    /// <summary>Places the signature on the page as it is displayed, whatever its rotation or crop.</summary>
    internal PdfVisibleSignatureAppearanceOptions CreateAppearance(PdfDocument document, string signer, DateTimeOffset time, string? imagePath,
        Func<string, FileStream> open, CancellationToken cancellationToken) {
        IReadOnlyList<PdfPageLayoutInfo> pages = document.GetPageLayouts(cancellationToken);
        PdfPageLayoutInfo page = pages[PageNumber(pages.Count) - 1];
        (double left, double top) = Corner(page.VisualWidth, page.VisualHeight);
        if (left < 0 || top < 0 || left + Width > page.VisualWidth || top + Height > page.VisualHeight)
            throw new AgentUsageException(FormattableString.Invariant($"The signature is {Width} by {Height} points and doesn't fit on page {page.PageNumber} at that position."));
        PdfPageRectangle area = page.MapVisualRectangleToUserSpace(left, top, left + Width, top + Height);
        // A PDF that denies reading its content doesn't tell where its signatures are.
        if (document.InspectForViewing(cancellationToken).CanExtractContent && document.Inspect(cancellationToken: cancellationToken).FormFields.Where(static field => field.IsSignatureField)
            .SelectMany(static field => field.Widgets).Any(other => other.PageNumber == page.PageNumber &&
                other.X1 < area.Right && other.X2 > area.Left && other.Y1 < area.Top && other.Y2 > area.Bottom))
            throw new AgentUsageException("Another signature is already at that position on page " + page.PageNumber.ToString(CultureInfo.InvariantCulture) + ". Choose another position or page.");

        var lines = new List<string> { "Signed by " + signer };
        if (!string.IsNullOrWhiteSpace(Reason)) lines.Add("Reason: " + OneLine(Reason));
        if (!string.IsNullOrWhiteSpace(Location)) lines.Add("Location: " + OneLine(Location));
        lines.Add("Date: " + time.ToString("yyyy-MM-dd HH:mm:ss zzz", CultureInfo.InvariantCulture));
        return new PdfVisibleSignatureAppearanceOptions {
            PageNumber = page.PageNumber, X = area.Left, Y = area.Bottom, Width = area.Width, Height = area.Height,
            Text = string.Join('\n', lines), Font = InstalledFont(), FontSize = 9 / page.UserUnit,
            ImageBytes = imagePath is null ? null : ReadImage(imagePath, open), ImagePadding = 4 / page.UserUnit, TextBesideImage = true,
            // The border is one page unit wide, which is far too heavy on pages with enlarged units.
            ShowBorder = page.UserUnit <= 1
        };
    }

    // Line breaks could push the rest of the text out of the box.
    private static string OneLine(string text) => string.Join(' ', text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));

    private int PageNumber(int pageCount) {
        if (Page is null) return 1;
        if (Page.Equals("last", StringComparison.OrdinalIgnoreCase)) return pageCount;
        if (!int.TryParse(Page, NumberStyles.None, CultureInfo.InvariantCulture, out int number) || number < 1)
            throw new AgentUsageException("The page of a signature must be a page number or last.");
        return number <= pageCount ? number
            : throw new AgentUsageException("The signature can't go on page " + Page + ": the PDF has " + pageCount.ToString(CultureInfo.InvariantCulture) + " page(s).");
    }

    private (double Left, double Top) Corner(double pageWidth, double pageHeight) {
        string position = (Position ?? "bottom-right").ToLowerInvariant();
        double center = (pageWidth - Width) / 2, right = pageWidth - Width - Margin, bottom = pageHeight - Height - Margin;
        switch (position) {
            case "top-left": return (Margin, Margin);
            case "top-center": return (center, Margin);
            case "top-right": return (right, Margin);
            case "bottom-left": return (Margin, bottom);
            case "bottom-center": return (center, bottom);
            case "bottom-right": return (right, bottom);
        }
        string[] parts = position.Split(',');
        return parts.Length == 2 && Distance(parts[0]) is { } left && Distance(parts[1]) is { } top ? (left, top)
            : throw new AgentUsageException("The position of a signature must be top-left, top-center, top-right, bottom-left, bottom-center, bottom-right, or its distance from the left and top page edges in points, such as 72,600.");

        static double? Distance(string text) => double.TryParse(text, NumberStyles.AllowDecimalPoint | NumberStyles.AllowLeadingWhite,
            CultureInfo.InvariantCulture, out double value) && double.IsFinite(value) ? value : null;
    }

    private static PdfEmbeddedFont InstalledFont() {
        var options = new PdfCreateOptions();
        return options.TryUseDefaultDocumentFontFallback(requireEmbeddedFont: true) ? options.EmbeddedFonts[options.DefaultFont]
            : throw new AgentUsageException("A visible signature needs an installed TrueType font, such as Arial, Liberation Sans or DejaVu Sans.");
    }

    private static byte[] ReadImage(string path, Func<string, FileStream> open) {
        const string error = "Select one local signature image of at most 20 MB.";
        if (!File.Exists(path)) throw new AgentUsageException(error);
        byte[] bytes = OfficeImoAgentService.ReadBoundedInput(open(path), MaximumImageBytes, error);
        if (!PdfDocument.TryValidateImageBytes(bytes, out OfficeImageInfo? image, out string? reason))
            throw new AgentUsageException("The signature image can't be used: " + reason);
        return image is { Width: > 0, Height: > 0 } ? bytes : throw new AgentUsageException("The signature image can't be used: its size can't be read.");
    }
}
