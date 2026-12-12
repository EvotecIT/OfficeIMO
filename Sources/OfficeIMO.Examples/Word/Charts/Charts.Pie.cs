using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Charts {
        public static void Example_PieChart(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with a pie chart");
            string filePath = System.IO.Path.Combine(folderPath, "PieChart.docx");
            using WordDocument document = WordDocument.Create(filePath);
            var pieChart = document.AddChart(OfficeChartType.Pie,
                new OfficeChartData(new[] { "Poland", "USA", "Brazil" }, new[] { new OfficeSeries("Values", new double[] { 15, 30, 20 }) }),
                new OfficeChartOptions { Title = "Pie chart" });
            document.Save();

            if (openWord) document.OpenInApplication();
        }
    }
}
