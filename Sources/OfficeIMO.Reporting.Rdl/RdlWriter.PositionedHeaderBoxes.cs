using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private IReadOnlyList<XElement>? WriteReportHeaderBoxes(IReadOnlyList<ReportItem> bands,
        IReadOnlyList<ReportSpanningBox>? boxes, double width) {
        if (boxes is not { Count: > 0 }) return null;
        var anchors = new Dictionary<int, (ReportBandAnchor Anchor, bool MayMove)>();
        double top = 0;
        bool mayMove = false;
        foreach (var item in bands) {
            _token.ThrowIfCancellationRequested();
            if (item is ReportPositionedBandItem band) {
                if (band.AnchorAt(top) is { } anchor) anchors.Add(anchor.Id, (anchor, mayMove));
                mayMove |= !band.CanReserveHeight;
            }
            top += BandHeight(item);
        }

        var items = new List<XElement>();
        foreach (var box in boxes.OfType<ReportHeaderSpanningBox>()) {
            _token.ThrowIfCancellationRequested();
            if (!anchors.TryGetValue(box.StartBand, out var start) || !anchors.TryGetValue(box.EndBand, out var end)
                || box.StartOffset < 0 || box.StartOffset > start.Anchor.Height + .001
                || box.EndOffset < 0 || box.EndOffset > end.Anchor.Height + .001
                || box.Left < 0 || box.Right > width + .001 || box.Right - box.Left <= box.Thickness) {
                throw HeaderBoxError();
            }
            double y = start.Anchor.Top + box.StartOffset;
            double height = end.Anchor.Top + box.EndOffset - y;
            if (height <= box.Thickness) throw HeaderBoxError();
            if (start.MayMove || end.MayMove) {
                _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_HEADER_BOX_ANCHORS", OfficeDiagnosticSeverity.Warning,
                    "The RDL rectangle uses the authored report-header band heights. Its edges do not track runtime growth or collapsed bands.",
                    "Report header", lossKind: OfficeConversionLossKind.Omission));
            }
            var rectangle = new ReportRectangle(box.Left, y, box.Right - box.Left, height);
            items.Add(WritePositionedBox(new ReportFilledBox(rectangle, box.FillRgb, 0) {
                Stroke = new ReportBoxStroke(box.StrokeRgb, box.Thickness)
            }, rectangle));
        }
        return items;

        static ReportException HeaderBoxError() => new("RDL_EXPORT_CRYSTAL_HEADER_BOX_ANCHORS", "Report header",
            "The spanning box requires two valid report-header anchors within the printable width.");
    }
}
