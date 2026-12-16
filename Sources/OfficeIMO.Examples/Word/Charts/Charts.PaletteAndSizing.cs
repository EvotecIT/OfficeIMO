using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word
{
    internal static partial class Charts
    {
        // Demo: series and slice colors + full-width sizing helpers
        public static void Example_Charts_PaletteAndSizing(string folderPath, bool openWord)
        {
            Console.WriteLine("[*] Creating chart palette & sizing demo");
            string filePath = System.IO.Path.Combine(folderPath, "Charts.PaletteAndSizing.docx");
            using var doc = WordDocument.Create(filePath);
            // A quick intro
            doc.AddParagraph("Chart Palette & Sizing Showcase").Style(WordParagraphStyle.Heading1);
            doc.AddParagraph("This example sets series and slice colors through the chart data and fits charts to the page content width.");
            // Build some sample data
            var categories = new List<string>
            {
                "Q1",
                "Q2",
                "Q3",
                "Q4"
            };
            // 1) Pie chart with semantic categories
            doc.AddParagraph("Pie (outcome colors per slice)").Style(WordParagraphStyle.Heading2);
            var pie = doc.AddChart(OfficeChartType.Pie,
                new OfficeChartData(new[] { "Passed", "Failed", "Skipped" }, new[] { new OfficeSeries("Values", new double[] { 42, 30, 5 }) {
                    PointColors = new OfficeIMO.OfficeColor?[] { OfficeIMO.OfficeColor.Parse("#2fb344"), OfficeIMO.OfficeColor.Parse("#f76707"), OfficeIMO.OfficeColor.Parse("#868e96") }
                } }),
                new OfficeChartOptions { Title = "Rules outcome", Width = OfficeIMO.OfficeLength.Pixels(600), Height = OfficeIMO.OfficeLength.Pixels(320) });
            pie.Legend(OfficeChartLegendPosition.Right).WidthToPageContent(1.0,OfficeIMO.OfficeLength.Pixels(320));
            // 2) Bar chart (ColorBlindSafe palette)
            doc.AddParagraph("Bar (color-blind safe colors)").Style(WordParagraphStyle.Heading2);
            var bar = doc.AddChart(OfficeChartType.BarClustered, new OfficeChartData(categories, new[] {
                new OfficeSeries("EMEA", new double[] { 10, 13, 16, 18 }) { Color = OfficeIMO.OfficeColor.Parse("#0072B2") },
                new OfficeSeries("APAC", new double[] { 9, 12, 14, 20 }) { Color = OfficeIMO.OfficeColor.Parse("#E69F00") },
                new OfficeSeries("AMER", new double[] { 8, 15, 17, 19 }) { Color = OfficeIMO.OfficeColor.Parse("#009E73") }
            }), new OfficeChartOptions { Title = "Quarterly revenue", Width = OfficeIMO.OfficeLength.Pixels(600), Height = OfficeIMO.OfficeLength.Pixels(320) });
            bar.WidthToPageContent(1.0,OfficeIMO.OfficeLength.Pixels(320));
            // 3) Line chart (Monochrome palette), then override 1 series
            doc.AddParagraph("Line (gray series with one override)").Style(WordParagraphStyle.Heading2);
            var line = doc.AddChart(OfficeChartType.Line, new OfficeChartData(categories, new[] {
                new OfficeSeries("Throughput", new double[] { 100, 140, 180, 220 }) { Color = OfficeIMO.OfficeColor.Parse("#495057") },
                new OfficeSeries("Latency", new double[] { 80, 60, 70, 50 }) { Color = OfficeIMO.OfficeColor.Parse("#868e96") }
            }), new OfficeChartOptions { Title = "KPIs", Width = OfficeIMO.OfficeLength.Pixels(600), Height = OfficeIMO.OfficeLength.Pixels(320) });
            line.SetSeriesColor(1, OfficeIMO.OfficeColor.Parse("#d63939")) // emphasize Latency (series index 1)
            .WidthToPageContent(1.0,OfficeIMO.OfficeLength.Pixels(320));
            // 4) Soft palette with no semantics
            doc.AddParagraph("Area (soft colors)").Style(WordParagraphStyle.Heading2);
            var area = doc.AddChart(OfficeChartType.Area, new OfficeChartData(categories, new[] {
                new OfficeSeries("CPU", new double[] { 30, 45, 55, 35 }) { Color = OfficeIMO.OfficeColor.Parse("#74c0fc") },
                new OfficeSeries("Memory", new double[] { 40, 50, 60, 70 }) { Color = OfficeIMO.OfficeColor.Parse("#8ce99a") }
            }), new OfficeChartOptions { Title = "Utilization", Width = OfficeIMO.OfficeLength.Pixels(600), Height = OfficeIMO.OfficeLength.Pixels(320) });
            area.WidthToPageContent(1.0,OfficeIMO.OfficeLength.Pixels(320));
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