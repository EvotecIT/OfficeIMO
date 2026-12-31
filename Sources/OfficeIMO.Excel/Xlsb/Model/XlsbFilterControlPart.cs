using OfficeIMO.Excel.Xlsb.Biff12;

namespace OfficeIMO.Excel.Xlsb.Model;

/// <summary>A part with the slicers or timelines of a worksheet, or with the cache behind some. The native part is among the workbook's related parts.</summary>
/// <param name="Kind">The list that names the part.</param>
/// <param name="RelationshipId">The relationship by which the workbook or worksheet names it.</param>
/// <param name="PartName">The name of the native part, without a leading slash.</param>
/// <param name="Definition">The content as an XML part. A cache names the tabs of its pivot tables by their place in the workbook.</param>
internal sealed record XlsbFilterControlPart(XlsbFilterControlKind Kind, string RelationshipId, string PartName, byte[] Definition);
