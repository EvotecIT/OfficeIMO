namespace OfficeIMO.Excel.LegacyXls.Model;

internal sealed record LegacyXlsEmbeddedChart(int Offset, int EndOffset, IReadOnlyList<LegacyXlsChartRecord> Records);
