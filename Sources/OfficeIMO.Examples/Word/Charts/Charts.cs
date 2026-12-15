
using OfficeIMO.Word;

using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Word {
    internal static partial class Charts {
        public static void Example_AddingMultipleCharts(string folderPath, bool openWord) {
            Console.WriteLine("[*] Creating standard document with charts");
            string filePath = System.IO.Path.Combine(folderPath, "Charts Document2.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                List<string> categories = new List<string>() { "Food", "Housing", "Mix", "Data" };

                var paragraphToTest = document.AddParagraph("Test showing adding chart right to existing paragraph");

                document.AddParagraph("This is a bar chart 1");
                var barChart1 = document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(categories, new[] {
                    new OfficeSeries("Brazil", new double[] { 10, 35, 18, 23 }) { Color = OfficeIMO.OfficeColor.Brown },
                    new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = OfficeIMO.OfficeColor.Green },
                    new OfficeSeries("USA", new double[] { 10, 35, 18, 23 }) { Color = OfficeIMO.OfficeColor.Parse("#3F64D7") }
                }), new OfficeChartOptions { Title = "New title" });

                Console.WriteLine("Title: " + barChart1.Title);

                barChart1.Title = "New title 2";
                Console.WriteLine("Title: " + barChart1.Title);

                Console.WriteLine("Charts count: " + document.Sections[0].Charts.Count);

                document.AddParagraph("This is a bar chart 2");
                var barChart2 = document.AddChart(OfficeChartType.BarClustered, new OfficeChartData(new[] { "Food" }, new[] {
                    new OfficeSeries("USA", new double[] { 15 }) { Color = Color.Aqua },
                    new OfficeSeries("Poland", new double[] { 11 }) { Color = Color.Blue }
                }), new WordChartOptions { RoundedCorners = true });

                Console.WriteLine("Charts count: " + document.Sections[0].Charts.Count);

                document.AddParagraph("This is a pie chart with 2 pies");
                var pieChart2 = document.AddChart(OfficeChartType.Pie,
                    new OfficeChartData(new[] { "Poland", "USA" }, new[] { new OfficeSeries("Values", new double[] { 15, 30 }) }),
                    new OfficeChartOptions { Title = "Test" });

                document.AddParagraph("This is a pie chart with 3 pies");
                document.AddChart(OfficeChartType.Pie,
                    new OfficeChartData(new[] { "Poland", "USA", "Brazil" }, new[] { new OfficeSeries("Values", new[] { 16, 30, 20.2 }) }),
                    new OfficeChartOptions { Title = "Test1" }).Title("new title");

                var paragraphForChart = document.AddParagraph("This is a pie chart - but assigned to paragraph");
                var pieChart1 = paragraphForChart.AddChart(OfficeChartType.Pie,
                    new OfficeChartData(new[] { "Poland", "Poland", "Poland" }, new[] { new OfficeSeries("Values", new double[] { 1, 10, 20 }) }),
                    new OfficeChartOptions { Title = "My super title" });

                document.AddParagraph("Adding a line chart as required 1");

                var lineChart = document.AddChart(OfficeChartType.Line, new OfficeChartData(categories, new[] {
                    new OfficeSeries("USA", new double[] { 10, 35, 18, 23 }) { Color = OfficeIMO.OfficeColor.Parse("#3F64D7") },
                    new OfficeSeries("Brazil", new double[] { 10, 35, 300, 18 }) { Color = OfficeIMO.OfficeColor.Brown },
                    new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = OfficeIMO.OfficeColor.Green }
                }));

                Console.WriteLine("Charts count: " + document.Sections[0].Charts.Count);

                document.AddParagraph("Adding a line chart as required 2");

                var lineChart2 = document.AddChart(OfficeChartType.Line, new OfficeChartData(categories, new[] {
                    new OfficeSeries("USA", new double[] { 10, 35, 50, 50 }) { Color = OfficeIMO.OfficeColor.Parse("#3F64D7") },
                    new OfficeSeries("Brazil", new double[] { 10, 35, 300, 18 }) { Color = OfficeIMO.OfficeColor.Brown },
                    new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = OfficeIMO.OfficeColor.Green }
                }));

                Console.WriteLine("Charts count: " + document.Sections[0].Charts.Count);

                // adding charts to paragraphs directly
                var paragraph = document.AddParagraph("This is a bar chart - but assigned to paragraph 1");
                var barChart3 = paragraph.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(categories, new[] {
                    new OfficeSeries("Brazil", new double[] { 10, 35, 18, 23 }) { Color = OfficeIMO.OfficeColor.Brown },
                    new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = OfficeIMO.OfficeColor.Green },
                    new OfficeSeries("USA", new double[] { 10, 35, 18, 23 }) { Color = OfficeIMO.OfficeColor.Parse("#3F64D7") }
                }));

                Console.WriteLine("Charts count: " + document.Sections[0].Charts.Count);

                var paragraph1 = document.AddParagraph("This is a bar chart - but assigned to paragraph 2");
                var barChart5 = paragraph1.AddChart(OfficeChartType.BarClustered,
                    new OfficeChartData(new[] { "Food" }, new[] { new OfficeSeries("USA", new double[] { 15 }) { Color = Color.Aqua } }),
                    new WordChartOptions { RoundedCorners = true });

                Console.WriteLine("Charts count: " + document.Sections[0].Charts.Count);

                var paragraph2 = document.AddParagraph("This is a pie chart - but assigned to paragraph");
                var pieChart4 = paragraph2.AddChart(OfficeChartType.Pie,
                    new OfficeChartData(new[] { "Poland", "USA", "Brazil" }, new[] { new OfficeSeries("Values", new double[] { 15, 18, 10 }) }));

                var paragraph3 = document.AddParagraph("Adding a line chart as required 1 - but assigned to paragraph");
                var lineChart3 = paragraph3.AddChart(OfficeChartType.Line, new OfficeChartData(categories, new[] {
                    new OfficeSeries("USA", new double[] { 10, 35, 18, 23 }) { Color = OfficeIMO.OfficeColor.Parse("#3F64D7") },
                    new OfficeSeries("Brazil", new double[] { 10, 35, 300, 18 }) { Color = OfficeIMO.OfficeColor.Brown },
                    new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = OfficeIMO.OfficeColor.Green }
                }));

                Console.WriteLine("Charts count: " + document.Sections[0].Charts.Count);

                var paragraph4 = document.AddParagraph("Adding a line chart as required 2 - but assigned to paragraph");
                var lineChart4 = paragraph4.AddChart(OfficeChartType.Line, new OfficeChartData(categories, new[] {
                    new OfficeSeries("USA", new double[] { 10, 35, 18, 23 }) { Color = OfficeIMO.OfficeColor.Parse("#3F64D7") },
                    new OfficeSeries("Brazil", new double[] { 10, 35, 300, 18 }) { Color = OfficeIMO.OfficeColor.Brown },
                    new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = OfficeIMO.OfficeColor.Green }
                }));

                Console.WriteLine("Charts count: " + document.Sections[0].Charts.Count);

                // let's add chart to first paragraph
                var lineChart5 = paragraphToTest.AddChart(OfficeChartType.Line, new OfficeChartData(categories, new[] {
                    new OfficeSeries("USA", new double[] { 10, 35, 18, 23 }) { Color = OfficeIMO.OfficeColor.Parse("#3F64D7") },
                    new OfficeSeries("Brazil", new double[] { 10, 35, 300, 18 }) { Color = OfficeIMO.OfficeColor.Brown },
                    new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = OfficeIMO.OfficeColor.Green }
                }));

                Console.WriteLine("Charts count: " + document.Sections[0].Charts.Count);

                var table = document.AddTable(3, 3);
                var barChart4 = table.Rows[0].Cells[0].Paragraphs[0].AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(categories, new[] {
                    new OfficeSeries("Brazil", new double[] { 10, 35, 18, 23 }) { Color = OfficeIMO.OfficeColor.Brown },
                    new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = OfficeIMO.OfficeColor.Green },
                    new OfficeSeries("USA", new double[] { 10, 35, 18, 23 }) { Color = OfficeIMO.OfficeColor.Parse("#3F64D7") }
                }));

                var areaChart = document.AddChart(OfficeChartType.Area, new OfficeChartData(categories, new[] {
                    new OfficeSeries("Brazil", new double[] { 100, 1, 18, 230 }) { Color = OfficeIMO.OfficeColor.Brown },
                    new OfficeSeries("Poland", new double[] { 13, 20, 230, 150 }) { Color = OfficeIMO.OfficeColor.Green },
                    new OfficeSeries("USA", new double[] { 10, 305, 18, 23 }) { Color = OfficeIMO.OfficeColor.Parse("#3F64D7") }
                }), new OfficeChartOptions { Title = "AreaChart" });
                areaChart.AddLegend(OfficeChartLegendPosition.Top);

                var scatterChart = document.AddChart(OfficeChartType.Scatter,
                    new OfficeChartData(new[] { "1", "2", "3" }, new[] { new OfficeSeries("Data", new double[] { 3, 2, 1 }) {
                        XValues = new double[] { 1, 2, 3 },
                        Color = OfficeIMO.OfficeColor.Red
                    } }),
                    new OfficeChartOptions { Title = "Scatter chart" });

                var radarChart = document.AddChart(OfficeChartType.Radar,
                    new OfficeChartData(categories, new[] { new OfficeSeries("USA", new double[] { 1, 5, 3, 2 }) { Color = OfficeIMO.OfficeColor.Blue } }),
                    new OfficeChartOptions { Title = "Radar chart" });

                var bar3d = document.AddChart(OfficeChartType.Column3DClustered,
                    new OfficeChartData(categories, new[] { new OfficeSeries("USA", new double[] { 5, 2, 3, 4 }) { Color = OfficeIMO.OfficeColor.DarkOrange } }),
                    new OfficeChartOptions { Title = "Bar3D chart" });

                var pie3d = document.AddChart(OfficeChartType.Pie3D,
                    new OfficeChartData(new[] { "Poland", "USA", "Brazil" }, new[] { new OfficeSeries("Values", new double[] { 15, 30, 20 }) }),
                    new OfficeChartOptions { Title = "Pie3D chart" });


                Console.WriteLine("Charts count: " + document.Sections[0].Charts.Count);
                Console.WriteLine("Images count: " + document.Sections[0].Images.Count);

                document.Save();

                if (openWord) document.OpenInApplication();
            }
        }
    }
}
