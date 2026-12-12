using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Pdf;

namespace PSWriteOffice.Services.Pdf;

/// <summary>Applies the table continuation parameters shared by the PDF-to-Excel and PDF-to-PowerPoint option cmdlets.</summary>
internal static class PdfTableContinuation {
    internal static PdfLogicalTableContinuationOptions Create(PdfLogicalTableContinuationOptions current, bool? merge,
        bool? suppressRepeatedHeaderRows, int? maxSegments, OfficeLength? geometryTolerance) {
        if (merge == null && suppressRepeatedHeaderRows == null && maxSegments == null && geometryTolerance == null) return current;
        if (geometryTolerance is { } tolerance && tolerance.ToPoints() < 0)
            throw new PSArgumentException("ContinuationGeometryTolerance cannot be negative.");
        return new PdfLogicalTableContinuationOptions {
            MaxRows = current.MaxRows,
            MergePageContinuations = merge ?? current.MergePageContinuations,
            SuppressRepeatedBodyHeaderRows = suppressRepeatedHeaderRows ?? current.SuppressRepeatedBodyHeaderRows,
            MaxSegmentsPerTable = maxSegments ?? current.MaxSegmentsPerTable,
            GeometryTolerance = geometryTolerance ?? current.GeometryTolerance,
            MinConfidence = current.MinConfidence
        };
    }
}
