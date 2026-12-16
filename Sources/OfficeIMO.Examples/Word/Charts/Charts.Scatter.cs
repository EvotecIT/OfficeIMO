using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class Charts {
        public static void Example_ScatterChart(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with a scatter chart");
            string filePath = System.IO.Path.Combine(folderPath, "ScatterChart.docx");
            using WordDocument document = WordDocument.Create(filePath);
            var scatterChart = document.AddChart(OfficeChartType.Scatter,
                new OfficeChartData(new[] { "1", "2", "3" }, new[] { new OfficeSeries("Data", new double[] { 3, 2, 1 }) { XValues = new double[] { 1, 2, 3 }, Color = Color.Red } }),
                new OfficeChartOptions { Title = "Scatter chart" });

            document.Save();

            if (openWord) document.OpenInApplication();
        }
    }
}
