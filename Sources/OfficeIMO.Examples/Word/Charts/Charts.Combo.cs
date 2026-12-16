using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class Charts {
        public static void Example_ComboChart(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with a combo chart");
            string filePath = System.IO.Path.Combine(folderPath, "ComboChart.docx");
            using WordDocument document = WordDocument.Create(filePath);
            List<string> categories = new() { "Food", "Housing", "Mix", "Data" };
            var comboChart = document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(categories, new[] {
                new OfficeSeries("Sales", new double[] { 10, 35, 18, 23 }) { Color = Color.Brown },
                new OfficeSeries("Trend", new double[] { 12, 30, 20, 25 }) {
                    Color = Color.Parse("#3F64D7"),
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line
                }
            }), new OfficeChartOptions { Title = "Combo chart" });
            comboChart.AddLegend(OfficeChartLegendPosition.Top);
            document.Save();

            if (openWord) document.OpenInApplication();
        }
    }
}
