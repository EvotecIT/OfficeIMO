namespace OfficeIMO.Excel.LegacyXls.Model;

internal sealed record LegacyXlsEmbeddedChart(int Offset, IReadOnlyList<LegacyXlsChartRecord> Records);
