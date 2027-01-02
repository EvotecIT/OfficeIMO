using System.Xml;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Html;

internal sealed class ReportFlowHtmlProjection {
    private readonly Dictionary<byte[], string> _imageTypes = new();
    private readonly List<OfficeDiagnostic> _diagnostics = new();

    internal ReportFlowHtmlProjection(IReadOnlyList<ReportFlowSection> sections, CancellationToken token) {
        _diagnostics.Add(new OfficeDiagnostic("REPORT_FLOW_LAYOUT", OfficeDiagnosticSeverity.Information,
            "The reading view reflows text and tables. It drops exact positions, paper margins and page breaks.",
            lossKind: OfficeConversionLossKind.Approximation));
        if (sections.Any(section => section.HasDetailColumns)) _diagnostics.Add(ReportFlowSection.ColumnLayoutLoss);
        if (sections.Any(section => section.RepeatsPageBands)) {
            _diagnostics.Add(new OfficeDiagnostic("REPORT_FLOW_REPEATED_BANDS", OfficeDiagnosticSeverity.Information,
                "Page headers and footers appear once per report section.",
                lossKind: OfficeConversionLossKind.Approximation));
        }
        if (sections.Any(section => section.RepeatsGroupHeaders)) {
            _diagnostics.Add(new OfficeDiagnostic("REPORT_FLOW_REPEATED_GROUP_HEADERS", OfficeDiagnosticSeverity.Information,
                "Group headers appear once per group in the reading view.", lossKind: OfficeConversionLossKind.Approximation));
        }
        if (sections.Any(section => section.HasSectionUnderlay)) {
            _diagnostics.Add(new OfficeDiagnostic("REPORT_FLOW_SECTION_UNDERLAY", OfficeDiagnosticSeverity.Information,
                "Underlaid header content appears in the reading order. Its overlap with following sections is omitted.",
                lossKind: OfficeConversionLossKind.Approximation));
        }

        for (int index = 0; index < sections.Count; index++) {
            token.ThrowIfCancellationRequested();
            var section = sections[index];
            string location = FormattableString.Invariant($"Section {index + 1}");
            var changes = new FlowChanges { DecorativeGeometry = section.HasSpanningDrawings };
            InspectItems(section.Header.Items, changes, location, token);
            InspectBands(section.Body, changes, location, token);
            if (section.Footer is { } footer) InspectItems(footer.Items, changes, location, token);
            AddDiagnostics(changes, location);
        }
    }

    internal IReadOnlyList<OfficeDiagnostic> Diagnostics => _diagnostics;

    internal string ImageMimeType(PlacedReportImage image) => _imageTypes[image.Bytes];

    private void InspectBands(IReadOnlyList<ReportBand> bands, FlowChanges changes, string location, CancellationToken token) {
        string? activeTable = null;
        foreach (var band in bands) {
            token.ThrowIfCancellationRequested();
            if (band.FlowRow is { } row) {
                if (!StringComparer.Ordinal.Equals(activeTable, row.TableName)) ValidateText(row.TableName, location);
                activeTable = row.TableName;
                foreach (var cell in row.Cells) InspectBands(cell, changes, location, token);
            } else {
                activeTable = null;
                InspectItems(band.Items, changes, location, token);
            }
        }
    }

    private void InspectItems(IReadOnlyList<PlacedReportItem> items, FlowChanges changes, string location, CancellationToken token) {
        foreach (var item in items) {
            token.ThrowIfCancellationRequested();
            switch (item) {
                case PlacedReportText text:
                    changes.PageFields |= text.DependsOnPage;
                    changes.MaskedText |= text.ReadingTextIsMasked && text.Value.Length != 0;
                    ValidateText(text.ReadingValue, location);
                    if (text.IsFlowVisible && text.ToolTip is { } toolTip) ValidateText(toolTip, location);
                    if (text.IsFlowVisible && text.FlowLabel is { } label) ValidateText(label, location);
                    changes.FixedText |= text.HasFixedTextOverflow && text.ReadingValue.Length != 0;
                    changes.DecorativeGeometry |= text.Appearance is { Frame: true } or { Shadow: true }
                        || text.Decoration.Top != ReportLineStyle.None || text.Decoration.Bottom != ReportLineStyle.None;
                    break;
                case PlacedReportImage image:
                    if (image.ToolTip is { } hint) ValidateText(hint, location);
                    ValidateImage(image, location, token);
                    break;
                case PlacedReportRule or PlacedReportFilledBox:
                    changes.DecorativeGeometry = true;
                    break;
                default:
                    throw new ReportException("REPORT_FLOW_ITEM", location, "The reading view cannot represent a report item.");
            }
        }
    }

    internal static void ValidateText(string text, string location) {
        try {
            XmlConvert.VerifyXmlChars(text);
        } catch (XmlException ex) {
            throw new ReportException("REPORT_FLOW_TEXT", location, "The report contains text that cannot be represented in HTML.", ex);
        }
    }

    private void ValidateImage(PlacedReportImage image, string location, CancellationToken token) {
        if (_imageTypes.ContainsKey(image.Bytes)) return;
        if (!OfficeImageReader.TryValidateContent(image.Bytes, null, out var info, token)
            || !OfficeImageInfo.IsBrowserPreviewSafeFormat(info.Format)) {
            throw new ReportException("REPORT_FLOW_IMAGE", location,
                "The report contains an invalid picture or a picture format without a qualified inline browser representation.");
        }
        _imageTypes.Add(image.Bytes, info.ContentType);
    }

    private void AddDiagnostics(FlowChanges changes, string location) {
        if (changes.PageFields) {
            _diagnostics.Add(new OfficeDiagnostic("REPORT_FLOW_PAGE_FIELDS", OfficeDiagnosticSeverity.Warning,
                "Page-dependent text, including page numbers and page totals, is omitted.", location,
                lossKind: OfficeConversionLossKind.Omission));
        }
        if (changes.FixedText) {
            _diagnostics.Add(new OfficeDiagnostic("REPORT_FLOW_FIXED_TEXT", OfficeDiagnosticSeverity.Information,
                "Fixed text boxes can display their full evaluated text in the reading view.", location,
                lossKind: OfficeConversionLossKind.Approximation));
        }
        if (changes.DecorativeGeometry) {
            _diagnostics.Add(new OfficeDiagnostic("REPORT_FLOW_DECORATION", OfficeDiagnosticSeverity.Information,
                "Drawn rules, boxes, frames and shadows are omitted.", location,
                lossKind: OfficeConversionLossKind.Omission));
        }
        if (changes.MaskedText) {
            _diagnostics.Add(new OfficeDiagnostic("REPORT_FLOW_MASKED_TEXT", OfficeDiagnosticSeverity.Warning,
                "Text masked by matching foreground and background colors is omitted.", location,
                lossKind: OfficeConversionLossKind.Omission));
        }
    }

    private sealed class FlowChanges {
        internal bool PageFields { get; set; }
        internal bool FixedText { get; set; }
        internal bool DecorativeGeometry { get; set; }
        internal bool MaskedText { get; set; }
    }
}
