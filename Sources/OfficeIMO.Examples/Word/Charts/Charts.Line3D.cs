using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class Charts {
        public static void Example_Line3DChart(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with a 3-D line chart");
            string filePath = System.IO.Path.Combine(folderPath, "Line3DChart.docx");
            using WordDocument document = WordDocument.Create(filePath);
            List<string> categories = new() { "Food", "Housing", "Mix", "Data" };
            var line3d = document.AddChart(OfficeChartType.Line3D,
                new OfficeChartData(categories, new[] { new OfficeSeries("USA", new double[] { 5, 2, 3, 4 }) { Color = Color.Purple } }),
                new OfficeChartOptions { Title = "Line3D chart" });
            document.Save();

            if (openWord) document.OpenInApplication();
        }
    }
}
