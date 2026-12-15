using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word
{
    internal static partial class Charts
    {
        // Demo: palettes + full-width sizing helpers
        public static void Example_Charts_PaletteAndSizing(string folderPath, bool openWord)
        {
            Console.WriteLine("[*] Creating chart palette & sizing demo");
            string filePath = System.IO.Path.Combine(folderPath, "Charts.PaletteAndSizing.docx");
            using var doc = WordDocument.Create(filePath);
            // A quick intro
            doc.AddParagraph("Chart Palette & Sizing Showcase").Style(WordParagraphStyles.Heading1);
            doc.AddParagraph("This example demonstrates the new chart helpers: ApplyPalette(...) and FitToPageContentWidth(...). ");
            // Build some sample data
            var categories = new List<string>
            {
                "Q1",
                "Q2",
                "Q3",
                "Q4"
            };
            // 1) Pie chart with semantic categories
            doc.AddParagraph("Pie (Professional palette, semantic outcomes)").Style(WordParagraphStyles.Heading2);
            var pie = doc.AddChart(OfficeChartType.Pie,
                new OfficeChartData(new[] { "Passed", "Failed", "Skipped" }, new[] { new OfficeSeries("Values", new double[] { 42, 30, 5 }) }),
                new OfficeChartOptions { Title = "Rules outcome", Width = OfficeIMO.OfficeLength.Pixels(600), Height = OfficeIMO.OfficeLength.Pixels(320) });
            pie.AddLegend(OfficeChartLegendPosition.Right);
            pie.ApplyPalette(WordChart.WordChartPalette.Professional, semanticOutcomes: true, applyToPies: true, applyToSeries: false).WidthToPageContent(1.0,OfficeIMO.OfficeLength.Pixels(320));
            // 2) Bar chart (ColorBlindSafe palette)
            doc.AddParagraph("Bar (ColorBlindSafe palette)").Style(WordParagraphStyles.Heading2);
            var bar = doc.AddChart(OfficeChartType.BarClustered, new OfficeChartData(categories, new[] {
                new OfficeSeries("EMEA", new double[] { 10, 13, 16, 18 }) { Color = OfficeIMO.OfficeColor.Black }, // initial color is overridden by palette
                new OfficeSeries("APAC", new double[] { 9, 12, 14, 20 }) { Color = OfficeIMO.OfficeColor.Black },
                new OfficeSeries("AMER", new double[] { 8, 15, 17, 19 }) { Color = OfficeIMO.OfficeColor.Black }
            }), new OfficeChartOptions { Title = "Quarterly revenue", Width = OfficeIMO.OfficeLength.Pixels(600), Height = OfficeIMO.OfficeLength.Pixels(320) });
            bar.ApplyPalette(WordChart.WordChartPalette.ColorBlindSafe).WidthToPageContent(1.0,OfficeIMO.OfficeLength.Pixels(320));
            // 3) Line chart (Monochrome palette), then override 1 series
            doc.AddParagraph("Line (MonochromeGray palette) with one override").Style(WordParagraphStyles.Heading2);
            var line = doc.AddChart(OfficeChartType.Line, new OfficeChartData(categories, new[] {
                new OfficeSeries("Throughput", new double[] { 100, 140, 180, 220 }) { Color = OfficeIMO.OfficeColor.Black },
                new OfficeSeries("Latency", new double[] { 80, 60, 70, 50 }) { Color = OfficeIMO.OfficeColor.Black }
            }), new OfficeChartOptions { Title = "KPIs", Width = OfficeIMO.OfficeLength.Pixels(600), Height = OfficeIMO.OfficeLength.Pixels(320) });
            line.ApplyPalette(WordChart.WordChartPalette.MonochromeGray).SetSeriesColor(1, OfficeIMO.OfficeColor.Parse("#d63939")) // emphasize Latency (series index 1)
            .WidthToPageContent(1.0,OfficeIMO.OfficeLength.Pixels(320));
            // 4) Soft palette with no semantics
            doc.AddParagraph("Area (Soft palette, no semantics)").Style(WordParagraphStyles.Heading2);
            var area = doc.AddChart(OfficeChartType.Area, new OfficeChartData(categories, new[] {
                new OfficeSeries("CPU", new double[] { 30, 45, 55, 35 }) { Color = OfficeIMO.OfficeColor.Black },
                new OfficeSeries("Memory", new double[] { 40, 50, 60, 70 }) { Color = OfficeIMO.OfficeColor.Black }
            }), new OfficeChartOptions { Title = "Utilization", Width = OfficeIMO.OfficeLength.Pixels(600), Height = OfficeIMO.OfficeLength.Pixels(320) });
            area.ApplyPalette(WordChart.WordChartPalette.Soft, semanticOutcomes: false).WidthToPageContent(1.0,OfficeIMO.OfficeLength.Pixels(320));
            // Save/Open
            try
            {
                doc.Save(filePath);
            }
            catch
            {
                doc.Save();
            }

            if (openWord)
                doc.OpenInApplication(filePath);
        }
    }
}