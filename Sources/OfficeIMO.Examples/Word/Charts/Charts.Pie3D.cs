using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static partial class Charts {
        public static void Example_Pie3DChart(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating document with a 3-D pie chart");
            string filePath = System.IO.Path.Combine(folderPath, "Pie3DChart.docx");
            using WordDocument document = WordDocument.Create(filePath);
            var pie3d = document.AddChart(OfficeChartType.Pie3D,
                new OfficeChartData(new[] { "Poland", "USA", "Brazil" }, new[] { new OfficeSeries("Values", new double[] { 15, 30, 20 }) }),
                new OfficeChartOptions { Title = "Pie3D chart" });
            document.Save();

            if (openWord) document.OpenInApplication();
        }
    }
}
