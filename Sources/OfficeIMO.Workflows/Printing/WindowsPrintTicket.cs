using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Workflows;

/// <summary>
/// Reads finishing and borderless support from a Windows PrintCapabilities document and writes the PrintTicket that requests them.
/// DEVMODE has no public fields for either, so they travel to the driver as Print Schema features. Kept free of Windows calls so
/// it can be checked on every platform.
/// </summary>
internal static class WindowsPrintTicket {
    internal static readonly XNamespace Framework = "http://schemas.microsoft.com/windows/2003/08/printing/printschemaframework";
    internal static readonly XNamespace Keywords = "http://schemas.microsoft.com/windows/2003/08/printing/printschemakeywords";
    private const int MaximumDocumentBytes = 16 * 1024 * 1024;

    // Job-wide features come first: they cover every document in the job, which is what one OfficeIMO job is.
    private static readonly string[] StapleFeatures = ["JobStapleAllDocuments", "DocumentStaple"];
    private static readonly string[] PunchFeatures = ["JobHolePunch", "DocumentHolePunch"];
    private const string BorderlessFeature = "PageBorderless", QualityFeature = "PageOutputQuality";
    private static readonly (PdfPrintQuality Quality, string Option)[] QualityOptions = [
        (PdfPrintQuality.Draft, "Draft"), (PdfPrintQuality.Normal, "Normal"), (PdfPrintQuality.High, "High")
    ];
    // Print Schema hole-punch options name only the edge, so they map to the printer's default punch; the left edge is preferred.
    private static readonly string[] PunchEdges = ["LeftEdge", "TopEdge", "RightEdge", "BottomEdge"];

    private static readonly (PdfPrintFinishing Finishing, string Option)[] StapleOptions = [
        (PdfPrintFinishing.StapleTopLeft, "StapleTopLeft"), (PdfPrintFinishing.StapleTopRight, "StapleTopRight"),
        (PdfPrintFinishing.StapleBottomLeft, "StapleBottomLeft"), (PdfPrintFinishing.StapleBottomRight, "StapleBottomRight"),
        (PdfPrintFinishing.StapleDualLeft, "StapleDualLeft"), (PdfPrintFinishing.StapleDualRight, "StapleDualRight"),
        (PdfPrintFinishing.StapleDualTop, "StapleDualTop"), (PdfPrintFinishing.StapleDualBottom, "StapleDualBottom"),
        (PdfPrintFinishing.SaddleStitch, "SaddleStitch")
    ];

    /// <summary>
    /// What a queue's PrintCapabilities offer: finishings, borderless printing (null when the driver does not describe it) and the print
    /// qualities of <c>PageOutputQuality</c> (empty when the driver keeps quality only in DEVMODE).
    /// </summary>
    internal sealed record Support(IReadOnlyList<PdfPrintFinishing> Finishings, bool? Borderless) {
        internal static readonly Support None = new([], null);
        internal IReadOnlyList<PdfPrintQuality> Qualities { get; init; } = [];
    }

    /// <summary>One Print Schema feature and option to set, named by their keywords.</summary>
    internal readonly record struct Selection(string Feature, string Option);

    internal static Support ReadSupport(byte[] capabilities) {
        XElement root = Load(capabilities);
        var finishings = new List<PdfPrintFinishing>();
        IReadOnlyList<string> staples = Options(root, StapleFeatures).Options;
        foreach ((PdfPrintFinishing finishing, string option) in StapleOptions)
            if (staples.Contains(option, StringComparer.Ordinal)) finishings.Add(finishing);
        if (Options(root, PunchFeatures).Options.Any(option => PunchEdges.Contains(option, StringComparer.Ordinal))) finishings.Add(PdfPrintFinishing.Punch);
        (string? borderlessFeature, IReadOnlyList<string> borderless) = Options(root, [BorderlessFeature]);
        IReadOnlyList<string> qualities = Options(root, [QualityFeature]).Options;
        return new(finishings, borderlessFeature is null ? null : borderless.Contains("Borderless", StringComparer.Ordinal)) {
            Qualities = QualityOptions.Where(item => qualities.Contains(item.Option, StringComparer.Ordinal)).Select(item => item.Quality).ToArray()
        };
    }

    /// <summary>
    /// Chooses the features and options that carry the request on this queue, refusing anything its PrintCapabilities do not offer before
    /// a job exists. A print quality is selected only when the driver lists it under <c>PageOutputQuality</c>; otherwise it stays with
    /// DEVMODE. Returns no selections when nothing is requested.
    /// </summary>
    internal static IReadOnlyList<Selection> Select(IReadOnlyList<PdfPrintFinishing> finishings, bool borderless, byte[] capabilities,
        PdfPrintQuality quality = PdfPrintQuality.PrinterDefault) {
        if (finishings.Count == 0 && !borderless && quality == PdfPrintQuality.PrinterDefault) return [];
        XElement root = Load(capabilities);
        var selections = new List<Selection>();
        string? stapleFeature = Options(root, StapleFeatures).Feature;
        (string? punchFeature, IReadOnlyList<string> punches) = Options(root, PunchFeatures);
        Support offered = ReadSupport(capabilities);
        foreach (PdfPrintFinishing finishing in finishings) {
            if (!offered.Finishings.Contains(finishing))
                throw new NotSupportedException($"The printer does not offer the {finishing} finishing." + Offered(offered.Finishings));
            if (finishing == PdfPrintFinishing.Punch) {
                selections.Add(new(punchFeature!, PunchEdges.First(edge => punches.Contains(edge, StringComparer.Ordinal))));
            } else {
                string option = StapleOptions.First(item => item.Finishing == finishing).Option;
                if (selections.Any(selection => selection.Feature == stapleFeature))
                    throw new NotSupportedException("Windows printers take one staple position per job. Request a single staple finishing.");
                selections.Add(new(stapleFeature!, option));
            }
        }
        if (borderless) {
            if (offered.Borderless != true) throw new NotSupportedException("The printer does not offer borderless printing.");
            selections.Add(new(BorderlessFeature, "Borderless"));
        }
        if (offered.Qualities.Contains(quality)) selections.Add(new(QualityFeature, QualityOptions.First(item => item.Quality == quality).Option));
        return selections;
    }

    /// <summary>A PrintTicket holding only the selected features, merged by the driver into the job's own ticket.</summary>
    internal static byte[] BuildDelta(IReadOnlyList<Selection> selections) {
        var ticket = new XElement(Framework + "PrintTicket",
            new XAttribute(XNamespace.Xmlns + "psf", Framework), new XAttribute(XNamespace.Xmlns + "psk", Keywords), new XAttribute("version", 1),
            selections.Select(selection => new XElement(Framework + "Feature", new XAttribute("name", "psk:" + selection.Feature),
                new XElement(Framework + "Option", new XAttribute("name", "psk:" + selection.Option)))));
        using var stream = new MemoryStream();
        using (var writer = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new System.Text.UTF8Encoding(false), Indent = false })) ticket.Save(writer);
        return stream.ToArray();
    }

    /// <summary>The first selection the driver left out of the merged ticket, or null when it kept them all.</summary>
    internal static Selection? FindDropped(IReadOnlyList<Selection> selections, byte[] ticket) {
        if (selections.Count == 0) return null;
        XElement root = Load(ticket);
        foreach (Selection selection in selections) {
            XElement? feature = Features(root).FirstOrDefault(item => KeywordName(item, "name") == selection.Feature);
            if (feature is null || !feature.Elements(Framework + "Option").Any(option => KeywordName(option, "name") == selection.Option)) return selection;
        }
        return null;
    }

    /// <summary>Whether the selections carry the print quality, so DEVMODE must leave it alone.</summary>
    internal static bool CarriesQuality(IReadOnlyList<Selection> selections) => selections.Any(selection => selection.Feature == QualityFeature);

    /// <summary>Names a dropped selection in the words of the request.</summary>
    internal static string Describe(Selection selection) => selection.Feature == BorderlessFeature ? "borderless printing"
        : selection.Feature == QualityFeature ? "print quality"
        : PunchFeatures.Contains(selection.Feature, StringComparer.Ordinal) ? "hole punching" : selection.Option + " finishing";

    private static string Offered(IReadOnlyList<PdfPrintFinishing> finishings) =>
        finishings.Count == 0 ? " It offers none." : " It offers: " + string.Join(", ", finishings) + ".";

    private static (string? Feature, IReadOnlyList<string> Options) Options(XElement root, IReadOnlyList<string> names) {
        foreach (string name in names) {
            XElement? feature = Features(root).FirstOrDefault(item => KeywordName(item, "name") == name);
            if (feature is not null)
                return (name, feature.Elements(Framework + "Option").Select(option => KeywordName(option, "name")).OfType<string>().ToArray());
        }
        return (null, []);
    }

    // Features may nest inside other features (sub-features), so the whole tree is searched.
    private static IEnumerable<XElement> Features(XElement root) => root.Descendants(Framework + "Feature");

    /// <summary>The local name of a Print Schema keyword attribute value such as <c>psk:StapleTopLeft</c>; null for private keywords.</summary>
    private static string? KeywordName(XElement element, string attribute) {
        string? value = (string?)element.Attribute(attribute);
        if (value is null) return null;
        int colon = value.IndexOf(':');
        if (colon <= 0) return null;
        XNamespace? space = element.GetNamespaceOfPrefix(value.Substring(0, colon));
        return space == Keywords ? value.Substring(colon + 1) : null;
    }

    private static XElement Load(byte[] document) {
        if (document.Length == 0 || document.Length > MaximumDocumentBytes) throw new InvalidOperationException("The printer returned an invalid print ticket document.");
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = MaximumDocumentBytes };
        using var reader = XmlReader.Create(new MemoryStream(document, writable: false), settings);
        return XElement.Load(reader);
    }
}
