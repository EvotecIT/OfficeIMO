using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class Charts {
        public static void Example_LineChart(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with a line chart");
            string filePath = System.IO.Path.Combine(folderPath, "LineChart.docx");
            using WordDocument document = WordDocument.Create(filePath);
            List<string> categories = new() { "Food", "Housing", "Mix", "Data" };
            var lineChart = document.AddChart(OfficeChartType.Line, new OfficeChartData(categories, new[] {
                new OfficeSeries("USA", new double[] { 10, 35, 18, 23 }) { Color = Color.Parse("#3F64D7") },
                new OfficeSeries("Brazil", new double[] { 10, 35, 300, 18 }) { Color = Color.Brown },
                new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = Color.Green }
            }), new OfficeChartOptions { Title = "Line chart" });
            lineChart.AddLegend(OfficeChartLegendPosition.Top);
            document.Save();

            if (openWord) document.OpenInApplication();
        }
    }
}
