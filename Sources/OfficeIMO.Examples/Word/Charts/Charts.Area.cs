using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class Charts {
        public static void Example_AreaChart(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with an area chart");
            string filePath = System.IO.Path.Combine(folderPath, "AreaChart.docx");
            using WordDocument document = WordDocument.Create(filePath);
            List<string> categories = new() { "Food", "Housing", "Mix", "Data" };
            var areaChart = document.AddChart(OfficeChartType.Area, new OfficeChartData(categories, new[] {
                new OfficeSeries("Brazil", new double[] { 100, 1, 18, 230 }) { Color = Color.Brown },
                new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = Color.Green },
                new OfficeSeries("USA", new double[] { 10, 305, 18, 23 }) { Color = Color.Parse("#3F64D7") }
            }), new OfficeChartOptions { Title = "Area chart" });
            areaChart.AddLegend(OfficeChartLegendPosition.Top);
            document.Save();

            if (openWord) document.OpenInApplication();
        }
    }
}
