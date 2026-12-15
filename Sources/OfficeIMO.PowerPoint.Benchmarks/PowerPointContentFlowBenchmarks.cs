using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Configs;
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint.Benchmarks;

/// <summary>Measures editing charts and SmartArt, composing decks and exporting slides to PNG and SVG.</summary>
[MemoryDiagnoser]
[BenchmarkCategory("Performance")]
[GroupBenchmarksBy(BenchmarkLogicalGroupRule.ByCategory)]
public class PowerPointContentFlowBenchmarks {
    private const int Slides = 20;
    private byte[] _charts = Array.Empty<byte>();
    private byte[] _smartArt = Array.Empty<byte>();
    private byte[] _mixed = Array.Empty<byte>();

    [GlobalSetup]
    public void Setup() {
        _charts = CreateDeck(slide => AddChart(slide));
        _smartArt = CreateDeck(slide => AddSmartArt(slide));
        int index = 0;
        _mixed = CreateDeck(slide => {
            switch (index++ % 4) {
                case 0: AddText(slide); break;
                case 1: AddTable(slide); break;
                case 2: AddChart(slide); break;
                default: AddSmartArt(slide); break;
            }
        });
    }

    [Benchmark]
    [BenchmarkCategory("Charts")]
    public byte[] Charts() => Run(_charts, EditCharts);

    [Benchmark]
    [BenchmarkCategory("SmartArt")]
    public byte[] SmartArt() => Run(_smartArt, EditSmartArt);

    [Benchmark]
    [BenchmarkCategory("Layout")]
    public byte[] Layout() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Preset(PowerPointSlideSizePreset.Screen16x9);
        presentation.Compose(CreatePlan(), PowerPointCompositionOptions.FromBrief(new PowerPointDesignBrief(OfficeColor.Parse("#1F4E79"), "benchmark")));
        return presentation.ToBytes();
    }

    [Benchmark]
    [BenchmarkCategory("ImageExport")]
    public long ImageExport() => Export();

    private static byte[] Run(byte[] deck, Action<PowerPointDocument> flow) {
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(deck, writable: false));
        flow(presentation);
        return presentation.ToBytes();
    }

    private long Export() {
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(_mixed, writable: false));
        long bytes = 0;
        foreach (PowerPointSlide slide in presentation.Slides) {
            bytes += slide.ToImage().Length;
            bytes += slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg }).Length;
        }
        return bytes;
    }

    private static void EditCharts(PowerPointDocument presentation) {
        foreach (PowerPointSlide slide in presentation.Slides) {
            foreach (PowerPointChart chart in slide.Shapes.OfType<PowerPointChart>()) {
                chart.Title("Revenue by region");
                chart.TitleTextStyle(fontSize: OfficeLength.Points(18), bold: true);
                chart.Legend(OfficeChartLegendPosition.Bottom);
                chart.ValueAxisTitle("EUR thousands");
                chart.ValueAxisGridlines(showMajor: true);
                chart.DataLabels(showValue: true);
                chart.SetSeriesFillColor(0, OfficeColor.FromRgb(0x1F, 0x4E, 0x79));
            }
        }
    }

    private static void EditSmartArt(PowerPointDocument presentation) {
        foreach (PowerPointSlide slide in presentation.Slides) {
            foreach (PowerPointSmartArt smartArt in slide.Shapes.OfType<PowerPointSmartArt>()) {
                for (int node = 0; node < smartArt.NodeTexts.Count; node++) smartArt.NodeTexts[node] = "Step " + (node + 1);
            }
        }
    }

    private static byte[] CreateDeck(Action<PowerPointSlide> fill) {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            for (int i = 0; i < Slides; i++) fill(presentation.AddSlide());
            presentation.Save();
        }
        return stream.ToArray();
    }

    private static void AddText(PowerPointSlide slide) =>
        slide.AddTextBox("Quarterly results\nRevenue grew in every region", OfficeLength.Points(40), OfficeLength.Points(40), OfficeLength.Points(600), OfficeLength.Points(120));

    private static void AddTable(PowerPointSlide slide) {
        PowerPointTable table = slide.AddTableAt(5, 4, OfficeLength.Points(40), OfficeLength.Points(60), OfficeLength.Points(600), OfficeLength.Points(250));
        for (int row = 0; row < 5; row++) {
            for (int column = 0; column < 4; column++) table.GetCell(row, column).Text = row == 0 ? "Region " + column : (row * 100 + column).ToString(System.Globalization.CultureInfo.InvariantCulture);
        }
    }

    private static void AddChart(PowerPointSlide slide) =>
        slide.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(
            new[] { "North", "South", "East", "West" },
            new[] {
                new OfficeSeries("2025", new[] { 120d, 95d, 143d, 88d }),
                new OfficeSeries("2026", new[] { 131d, 102d, 150d, 97d })
            }));

    private static void AddSmartArt(PowerPointSlide slide) =>
        slide.AddSmartArt(OfficeDiagramKind.Process, new[] { "Discover", "Design", "Pilot", "Roll out" }, new OfficeRect(OfficeLength.Points(40), OfficeLength.Points(80), OfficeLength.Points(600), OfficeLength.Points(240)));

    private static PowerPointDeckPlan CreatePlan() =>
        new PowerPointDeckPlan()
            .AddSection("Service proposal", "A semantic plan keeps the story reusable while the design can change.", "cover")
            .AddProcess("Implementation path", "The plan describes content intent; the chosen design handles layout.",
                new[] {
                    new PowerPointProcessStep("Discover", "Collect constraints, dependencies, and service expectations."),
                    new PowerPointProcessStep("Design", "Choose target architecture and rollout rules."),
                    new PowerPointProcessStep("Pilot", "Validate the model with a controlled user group."),
                    new PowerPointProcessStep("Roll out", "Deliver in waves with clear reporting.")
                }, "process")
            .AddCardGrid("Scope of services", "Cards are semantic, so the same plan can choose a different grid.",
                new[] {
                    new PowerPointCardContent("Deployments", new[] { "Intune", "Autopilot", "Policy baseline" }),
                    new PowerPointCardContent("Operations", new[] { "Incident handling", "Monitoring", "Optimization" }),
                    new PowerPointCardContent("Consulting", new[] { "Roadmap", "Architecture", "Discovery" }),
                    new PowerPointCardContent("Audits", new[] { "Configuration", "Security review", "Modernization plan" })
                }, "cards")
            .AddCaseStudy("Managed workplace rollout",
                new[] {
                    new PowerPointCaseStudySection("Client", "A distributed organization needed a clear service story."),
                    new PowerPointCaseStudySection("Challenge", "Many locations and mixed hardware made delivery hard to explain."),
                    new PowerPointCaseStudySection("Solution", "Standardized onboarding, monitoring, and operating roles."),
                    new PowerPointCaseStudySection("Result", "Outcomes, metrics, and visual emphasis without hand placement.")
                },
                new[] { new PowerPointMetric("18", "sites"), new PowerPointMetric("420", "devices"), new PowerPointMetric("6", "workstreams") },
                "case-study");

    /// <summary>
    /// Runs each flow <paramref name="rounds"/> times after 10 warm-up rounds, with and without the SDK opened first in
    /// alternating order, and prints median time and allocation. Run it on two revisions in turn for an A/B.
    /// </summary>
    public static int RunMeasurements(int rounds) {
        var benchmark = new PowerPointContentFlowBenchmarks();
        benchmark.Setup();
        return PowerPointWithoutSdkFlowBenchmarks.Measure(rounds, new (string Name, Func<object> Work)[] {
            ("Charts", benchmark.Charts),
            ("SmartArt", benchmark.SmartArt),
            ("Layout", benchmark.Layout),
            ("ImageExport", () => benchmark.ImageExport())
        });
    }
}
