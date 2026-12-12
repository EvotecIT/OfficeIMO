using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class Charts {
        public static void Example_BarChart(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with a bar chart");
            string filePath = System.IO.Path.Combine(folderPath, "BarChart.docx");
            using WordDocument document = WordDocument.Create(filePath);
            List<string> categories = new() { "Food", "Housing", "Mix", "Data" };
            var barChart = document.AddChart(OfficeChartType.Column, new OfficeChartData(categories, new[] {
                new OfficeSeries("USA", new double[] { 10, 35, 18, 23 }, null, Color.Parse("#3F64D7")),
                new OfficeSeries("Brazil", new double[] { 15, 30, 8, 18 }, null, Color.Brown),
                new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }, null, Color.Green)
            }), new OfficeChartOptions { Title = "Bar chart" });
            barChart.AddLegend(OfficeChartLegendPosition.Top);
            document.Save();

            if (openWord) document.OpenInApplication();
        }
    }
}
