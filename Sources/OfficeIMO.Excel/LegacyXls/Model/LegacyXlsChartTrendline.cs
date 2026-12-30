namespace OfficeIMO.Excel.LegacyXls.Model;

/// <summary>A trendline as a SerAuxTrend record holds it. A linear one is a polynomial of order 1.</summary>
internal sealed record LegacyXlsChartTrendline(byte Kind, byte OrderOrPeriod, double? Intercept, bool ShowsEquation, bool ShowsRSquared, double Forward, double Backward);
