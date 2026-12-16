using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class Charts {
        public static void Example_Bar3DChart(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with a 3-D bar chart");
            string filePath = System.IO.Path.Combine(folderPath, "Bar3DChart.docx");
            using WordDocument document = WordDocument.Create(filePath);
            List<string> categories = new() { "Food", "Housing", "Mix", "Data" };
            var bar3d = document.AddChart(OfficeChartType.Column3DClustered,
                new OfficeChartData(categories, new[] { new OfficeSeries("USA", new double[] { 5, 2, 3, 4 }) { Color = Color.DarkOrange } }),
                new OfficeChartOptions { Title = "Bar3D chart" });
            document.Save();

            if (openWord) document.OpenInApplication();
        }
    }
}
