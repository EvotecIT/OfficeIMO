using System.Diagnostics;
using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Word;

internal sealed partial class ReportDocxWriter {
    private const int W = OfficeXmlNamespaces.WordprocessingML;
    private const string MainPart = "/word/document.xml";
    private const string MainContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
    private readonly OfficeOpcEditablePackage _package;
    private readonly OfficeXmlTree _document;
    private readonly CancellationToken _token;
    private readonly List<OfficeDiagnostic> _diagnostics = new();
    private long _remainingWork;

    private ReportDocxWriter(OfficeOpcEditablePackage package, int workLimit, CancellationToken token) {
        _package = package;
        _document = package.CreateXmlPart(MainPart, MainContentType, W, "document");
        package.AddRelationship(null, OfficeOpcPackage.OfficeDocumentRelationshipType, "word/document.xml");
        _remainingWork = workLimit;
        _token = token;
    }

    internal static OfficeConversionReport Write(ReportResult source, Stream destination, string? path,
        OfficeConversionLossPolicy lossPolicy, CancellationToken token) {
        if (lossPolicy is not (OfficeConversionLossPolicy.Block or OfficeConversionLossPolicy.Allow)) {
            throw new ArgumentOutOfRangeException(nameof(lossPolicy));
        }
        var timer = Stopwatch.StartNew();
        token.ThrowIfCancellationRequested();
        using var package = OfficeOpcEditablePackage.Create();
        var writer = new ReportDocxWriter(package, source.WorkLimit, token);
        writer.WriteSections(source.FlowSections);
        token.ThrowIfCancellationRequested();
        if (lossPolicy == OfficeConversionLossPolicy.Block && writer._diagnostics.Any(d => d.LossKind == OfficeConversionLossKind.Omission)) {
            throw new OfficeConversionException("The selected DOCX export policy blocks omitted content.",
                new OfficeConversionReport("Prepared report", "DOCX", null, 0, timer.Elapsed, writer._diagnostics));
        }

        using var buffer = new OfficeBoundedMemoryStream(source.WorkLimit);
        try {
            package.Save(buffer, outputParts: null, prepareLargeParts: false, token);
        } catch (Exception ex) when (OfficeOutputLimit.Is(ex)) {
            throw new ReportException("REPORT_WORK_LIMIT", "DOCX", "The serialized DOCX exceeds the run work limit.", ex);
        }
        token.ThrowIfCancellationRequested();
        OfficeStreamWriter.WriteAllBytesWithCancellation(destination, buffer.ToArray(), token);
        return new OfficeConversionReport("Prepared report", "DOCX", path, source.FlowSections.Count, timer.Elapsed, writer._diagnostics);
    }

    private void WriteSections(IReadOnlyList<ReportFlowSection> sections) {
        _diagnostics.Add(new OfficeDiagnostic("REPORT_DOCX_LAYOUT", OfficeDiagnosticSeverity.Information,
            "Editable paragraphs and tables reflow. Exact positions, band heights and page breaks are omitted.",
            lossKind: OfficeConversionLossKind.Approximation));
        if (sections.Any(section => section.HasDetailColumns)) _diagnostics.Add(ReportFlowSection.ColumnLayoutLoss);
        int body = Append(_document.Root, "body");
        for (int index = 0; index < sections.Count; index++) {
            _token.ThrowIfCancellationRequested();
            var source = sections[index];
            var losses = new SectionLosses(FormattableString.Invariant($"Section {index + 1}")) { Geometry = source.HasSpanningDrawings };
            WriteItems(body, source.Header.Items, losses);
            WriteBands(body, source.Body, losses);
            if (source.Footer is { } footer) WriteItems(body, footer.Items, losses);
            bool last = index == sections.Count - 1;
            int owner = last ? body : Append(Append(body, "p"), "pPr");
            WritePageSetup(Append(owner, "sectPr"), source.PageSetup, losses.Location, last);
            RecordLosses(source, losses);
        }
    }

    private void WritePageSetup(int section, ReportFlowPageSetup setup, string location, bool last) {
        const int maxWordPaperTwips = 31_680;
        int width = Twips(setup.Width, location, 1), height = Twips(setup.Height, location, 1);
        if (width > maxWordPaperTwips || height > maxWordPaperTwips) {
            throw new ReportException("REPORT_DOCX_GEOMETRY", location, "Word requires paper dimensions of at most 22 inches.");
        }
        int left = Twips(setup.LeftMargin, location), right = Twips(setup.RightMargin, location);
        int top = Twips(setup.TopMargin, location), bottom = Twips(setup.BottomMargin, location);
        if ((long)left + right >= width || (long)top + bottom >= height) {
            throw new ReportException("REPORT_DOCX_GEOMETRY", location, "The paper has no editable body area at DOCX precision.");
        }
        if (!last) Property(section, "type", "nextPage");
        int paper = Append(section, "pgSz");
        Attribute(paper, "w", Number(width));
        Attribute(paper, "h", Number(height));
        if (width > height) Attribute(paper, "orient", "landscape");
        int margins = Append(section, "pgMar");
        Attribute(margins, "top", Number(top));
        Attribute(margins, "right", Number(right));
        Attribute(margins, "bottom", Number(bottom));
        Attribute(margins, "left", Number(left));
        Attribute(margins, "header", "0");
        Attribute(margins, "footer", "0");
        Attribute(margins, "gutter", "0");
    }

    private void RecordLosses(ReportFlowSection source, SectionLosses losses) {
        const OfficeConversionLossKind omission = OfficeConversionLossKind.Omission;
        const OfficeConversionLossKind approximation = OfficeConversionLossKind.Approximation;
        if (source.RepeatsPageBands) Add("REPEATED_BANDS", "Page headers and footers appear once per report section.", approximation);
        if (source.RepeatsGroupHeaders) Add("REPEATED_GROUP_HEADERS", "Group headers appear once per group.", approximation);
        if (source.HasSectionUnderlay) Add("SECTION_UNDERLAY", "Underlaid header content appears in the reading order. Its overlap is omitted.", approximation);
        if (losses.Geometry) Add("DECORATION", "Drawn rules, boxes, frames and shadows are omitted.", omission);
        if (losses.PageFields) Add("PAGE_FIELDS", "Page-dependent text, including page numbers and page totals, is omitted.", omission);
        if (losses.MaskedText) Add("MASKED_TEXT", "Text masked by matching foreground and background colors is omitted.", omission);
        if (losses.FixedText) Add("FIXED_TEXT", "Fixed text boxes can display their full evaluated text.", approximation);
        if (losses.Bitmap) Add("BITMAP", "Bitmap pictures are re-encoded as PNG.", approximation);
        if (losses.DetailTable) Add("DETAIL_TABLE", "Aligned detail fields are written as editable tables with labelled columns.", approximation);

        void Add(string code, string message, OfficeConversionLossKind kind) =>
            _diagnostics.Add(new OfficeDiagnostic("REPORT_DOCX_" + code,
                kind == omission ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information,
                message, losses.Location, lossKind: kind));
    }

    private int Append(int parent, string name, int ns = W) {
        Charge(1);
        int node = _document.CreateElement(ns, name);
        _document.Append(parent, node);
        return node;
    }

    private void Attribute(int node, string name, string value, int ns = W) {
        Charge(value.Length + 1L);
        _document.SetAttribute(node, ns, name, value);
    }

    private void Property(int parent, string name, string value) =>
        Attribute(Append(parent, name), "val", value);

    private void Charge(long work) {
        _token.ThrowIfCancellationRequested();
        _remainingWork -= work;
        if (_remainingWork < 0) throw new ReportException("REPORT_WORK_LIMIT", "DOCX", "The editable DOCX exceeds the run work limit.");
    }

    private static int Twips(double points, string location, int minimum = 0) {
        double twips = Math.Round(points * 20, MidpointRounding.AwayFromZero);
        if (!(twips >= minimum && twips <= int.MaxValue)) {
            throw new ReportException("REPORT_DOCX_GEOMETRY", location, "A report dimension cannot be represented in DOCX twips.");
        }
        return (int)twips;
    }

    private static string Number(long value) => value.ToString(CultureInfo.InvariantCulture);

    private sealed class SectionLosses(string location) {
        internal string Location { get; } = location;
        internal bool Geometry { get; set; }
        internal bool PageFields { get; set; }
        internal bool MaskedText { get; set; }
        internal bool FixedText { get; set; }
        internal bool Bitmap { get; set; }
        internal bool DetailTable { get; set; }
    }
}
