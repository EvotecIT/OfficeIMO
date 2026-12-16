using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class Charts {
        public static void Example_BarChart(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with a bar chart");
            string filePath = System.IO.Path.Combine(folderPath, "BarChart.docx");
            using WordDocument document = WordDocument.Create(filePath);
            List<string> categories = new() { "Food", "Housing", "Mix", "Data" };
            var barChart = document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(categories, new[] {
                new OfficeSeries("USA", new double[] { 10, 35, 18, 23 }) { Color = Color.Parse("#3F64D7") },
                new OfficeSeries("Brazil", new double[] { 15, 30, 8, 18 }) { Color = Color.Brown },
                new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = Color.Green }
            }), new OfficeChartOptions { Title = "Bar chart" });
            barChart.AddLegend(OfficeChartLegendPosition.Top);
            document.Save();

            if (openWord) document.OpenInApplication();
        }
    }
}
