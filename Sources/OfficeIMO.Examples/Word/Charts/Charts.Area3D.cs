using OfficeIMO.Word;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class Charts {
        public static void Example_Area3DChart(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with a 3-D area chart");
            string filePath = System.IO.Path.Combine(folderPath, "Area3DChart.docx");
            using WordDocument document = WordDocument.Create(filePath);
            List<string> categories = new() { "Food", "Housing", "Mix", "Data" };
            var area3d = document.AddChart(OfficeChartType.Area3D,
                new OfficeChartData(categories, new[] { new OfficeSeries("USA", new double[] { 5, 2, 3, 4 }) { Color = Color.DarkBlue } }),
                new OfficeChartOptions { Title = "Area3D chart" });
            document.Save();

            if (openWord) document.OpenInApplication();
        }
    }
}
