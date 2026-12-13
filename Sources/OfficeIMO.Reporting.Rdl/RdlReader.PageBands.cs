using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlReader {
    private Dictionary<string, byte[]>? _embeddedImages;
    // Checking a picture decodes it, so many items that show one picture check it once.
    private readonly Dictionary<string, double> _aspectRatios = new(StringComparer.Ordinal);

    private ReportPageBands? ReadPageBands(XElement page, double width, bool onlySection) {
        var header = ReadPageBand(page, "PageHeader", width, onlySection);
        var footer = ReadPageBand(page, "PageFooter", width, onlySection);
        if (header is null && footer is null) return null;
        var headers = header is null ? Array.Empty<ReportItem>() : new ReportItem[] { header };
        bool headerCount = header?.UsesPageCount == true;
        return new ReportPageBands(headers, headers, footer is null ? Array.Empty<ReportItem>() : new ReportItem[] { footer },
            RequiresPageScope: UsesPage(header) || UsesPage(footer), FooterRequiresPageCount: footer?.UsesPageCount == true,
            FirstPageHeaderRequiresPageCount: headerCount, HeaderRequiresPageCount: headerCount);

        static bool UsesPage(ReportPositionedBandItem? band) => band is not null
            && (band.HidesContent!.DependsOnPage || band.Items.OfType<ReportTextItem>().Any(item => item.UsesPageScope));
    }

    private ReportPositionedBandItem? ReadPageBand(XElement page, string name, double width, bool onlySection) {
        if (Optional(page, name) is not { } element) return null;
        // Every section starts on a new page, so there is never a place for PrintBetweenSections to apply.
        Only(element, "Height", "PrintOnFirstPage", "PrintOnLastPage", "PrintBetweenSections", "ReportItems", "Style");
        CheckEmptyStyle(element);
        var visibility = new RdlPageBandVisibility(name == "PageHeader",
            HasTrueValue(element, "PrintOnFirstPage"), HasTrueValue(element, "PrintOnLastPage"), HasTrueValue(element, "PrintBetweenSections"));
        // The first and last page belong to a section, and page numbers run through the whole report.
        if (!onlySection && visibility.DependsOnPage) throw Unsupported(element);
        var items = Array.Empty<ReportItem>();
        if (Optional(element, "ReportItems") is { } content) {
            Only(content, "Textbox", "Image");
            items = content.Elements().Where(item => item.Name.Namespace == _ns).Select<XElement, ReportItem>(item => item.Name.LocalName == "Image"
                ? ReadImage(item)
                : ReadTextbox(item, null, null, null, Array.Empty<string>(), allowField: false, allowPage: true)).ToArray();
        }
        return new ReportPositionedBandItem(new ReportRectangle(0, 0, width, Length(element, "Height", null)), items) {
            HidesContent = visibility, ReservesMeasuredHeight = true
        };
    }

    private ReportImageItem ReadImage(XElement element) {
        Only(element, "Source", "Value", "MIMEType", "Sizing", "Left", "Top", "Width", "Height", "ToolTip", "Style");
        CheckEmptyStyle(element);
        // The other sources read a file, a web address or a query result.
        if (Required(element, "Source") is { Value: not "Embedded" } source) throw Unsupported(source);
        bool proportional = Optional(element, "Sizing")?.Value switch {
            "FitProportional" => true,
            "Fit" => false,
            _ => throw Unsupported(Optional(element, "Sizing") ?? element)
        };
        var value = Required(element, "Value");
        var toolTip = Optional(element, "ToolTip");
        if (toolTip?.Value.StartsWith("=", StringComparison.Ordinal) == true) throw Unsupported(toolTip);
        if (value.Value.StartsWith("=", StringComparison.Ordinal)) throw Unsupported(value);
        if (!EmbeddedImages().TryGetValue(value.Value, out byte[]? bytes)) {
            throw Error(value, "RDL_IMAGE_UNKNOWN", $"The report does not embed an image named '{value.Value}'.");
        }
        _token.ThrowIfCancellationRequested();
        if (!_aspectRatios.TryGetValue(value.Value, out double aspectRatio)) {
            if (!OfficeImageReader.TryValidateContent(bytes, null, _token, out var info) || info.Width <= 0 || info.Height <= 0) {
                throw Error(value, "RDL_IMAGE_DATA", $"The embedded image '{value.Value}' cannot be read.");
            }
            _aspectRatios.Add(value.Value, aspectRatio = (double)info.Width / info.Height);
        }
        var rectangle = Rectangle(element, null, null);
        if (rectangle.Width <= 0 || rectangle.Height <= 0) throw Error(element, "RDL_IMAGE_SIZE", "An image requires a positive size.");
        return new ReportImageItem(rectangle, bytes) {
            Name = element.Attribute("Name")?.Value, ResourceName = value.Value,
            KeptAspectRatio = proportional ? aspectRatio : null,
            ToolTip = string.IsNullOrEmpty(toolTip?.Value) ? null : toolTip!.Value
        };
    }

    private Dictionary<string, byte[]> EmbeddedImages() {
        if (_embeddedImages is not null) return _embeddedImages;
        var images = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        if (Optional(_root, "EmbeddedImages") is { } collection) {
            foreach (var element in collection.Elements(_ns + "EmbeddedImage")) {
                string name = Name(element);
                if (images.ContainsKey(name)) {
                    throw Error(element, "RDL_DUPLICATE_NAME", $"The embedded image '{name}' is defined more than once.");
                }
                try {
                    images.Add(name, Convert.FromBase64String(Required(element, "ImageData").Value));
                } catch (FormatException) {
                    throw Error(element, "RDL_IMAGE_DATA", $"The embedded image '{name}' is not valid Base64 data.");
                }
            }
        }
        return _embeddedImages = images;
    }

    /// <summary>
    /// True on a page where RDL leaves the header or footer out. On a report with a single page the header follows
    /// PrintOnFirstPage and the footer follows PrintOnLastPage.
    /// </summary>
    internal sealed class RdlPageBandVisibility(bool isHeader, bool onFirstPage, bool onLastPage, bool betweenSections) : ReportExpression("PageBandVisibility") {
        internal bool OnFirstPage => onFirstPage;
        internal bool OnLastPage => onLastPage;
        internal bool BetweenSections => betweenSections;
        internal override bool DependsOnPage => !onFirstPage || !onLastPage;
        // A footer also needs the count to tell a single page from the first of several.
        internal override bool DependsOnPageCount => isHeader ? !onLastPage : DependsOnPage;

        internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
            if (!DependsOnPage || scope.OmitPageFields) return false;
            bool first = scope.PageNumber == 1;
            bool last = scope.PageCount == scope.PageNumber;
            if (first && last) return isHeader ? !onFirstPage : !onLastPage;
            return first ? !onFirstPage : last && !onLastPage;
        }
    }
}
