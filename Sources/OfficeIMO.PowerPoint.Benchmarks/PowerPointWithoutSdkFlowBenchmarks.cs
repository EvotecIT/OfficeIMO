using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Configs;

namespace OfficeIMO.PowerPoint.Benchmarks;

/// <summary>Measures editing, saving and extracting text from a saved deck.</summary>
[MemoryDiagnoser]
[BenchmarkCategory("Performance")]
[GroupBenchmarksBy(BenchmarkLogicalGroupRule.ByCategory)]
public class PowerPointWithoutSdkFlowBenchmarks {
    private byte[] _deck = Array.Empty<byte>();
    private byte[] _image = Array.Empty<byte>();

    [Params(200)]
    public int Slides { get; set; }

    /// <summary>Flows whose output checks are skipped during setup.</summary>
    public ISet<string> UncheckedFlows { get; set; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    [GlobalSetup]
    public void Setup() {
        _deck = PowerPointUnchangedSaveWorkload.ReadDeck(Slides);
        _image = CreateImage(640, 480);
        if (!UncheckedFlows.Contains("Add")) {
            using var appended = PowerPointDocument.Load(new MemoryStream(AddWithoutSdk(), writable: false));
            if (appended.Slides.Count != Slides + 1 || appended.Slides[Slides].TextBoxes.Single().Text != "Quarterly results")
                throw new InvalidOperationException("The added slide did not survive the save.");
        }
        if (!UncheckedFlows.Contains("Edit")) {
            using var edited = PowerPointDocument.Load(new MemoryStream(EditWithoutSdk(), writable: false));
            if (edited.Slides.Count != Slides - 1 || !edited.Slides.SelectMany(slide => slide.TextBoxes).Any(box => box.Text == "Edited title"))
                throw new InvalidOperationException("The slide edits did not survive the save.");
        }
        if (!UncheckedFlows.Contains("TextBoxes")) Check(TextBoxes);
        if (!UncheckedFlows.Contains("Appearance")) Check(Appearance, compareParts: "ppt/slides/slide");
        if (!UncheckedFlows.Contains("Tables")) Check(Tables, compareParts: "ppt/slides/slide");
        if (!UncheckedFlows.Contains("Notes")) {
            using var savedNotes = PowerPointDocument.Load(new MemoryStream(NotesWithoutSdk(), writable: false));
            if (savedNotes.Slides.Count != Slides || savedNotes.Slides.Any(slide => !slide.Notes.TryGetText(out _)))
                throw new InvalidOperationException("The speaker notes did not survive the save.");
        }
        if (!UncheckedFlows.Contains("Layouts")) Check(Layouts, compareParts: "ppt/slideMasters/slideMaster");
        if (!UncheckedFlows.Contains("Themes")) Check(Themes, compareParts: "ppt/theme/theme");
        if (!UncheckedFlows.Contains("Extract")) CheckExtract();
    }

    [Benchmark]
    [BenchmarkCategory("Add")]
    public byte[] AddWithoutSdk() => Run(Add);

    [Benchmark]
    [BenchmarkCategory("Edit")]
    public byte[] EditWithoutSdk() => Run(Edit);

    [Benchmark]
    [BenchmarkCategory("TextBoxes")]
    public byte[] TextBoxesWithoutSdk() => Run(TextBoxes);

    [Benchmark]
    [BenchmarkCategory("Appearance")]
    public byte[] AppearanceWithoutSdk() => Run(Appearance);

    [Benchmark]
    [BenchmarkCategory("Tables")]
    public byte[] TablesWithoutSdk() => Run(Tables);

    [Benchmark]
    [BenchmarkCategory("Notes")]
    public byte[] NotesWithoutSdk() => Run(Notes);

    [Benchmark]
    [BenchmarkCategory("Layouts")]
    public byte[] LayoutsWithoutSdk() => Run(Layouts);

    [Benchmark]
    [BenchmarkCategory("Themes")]
    public byte[] ThemesWithoutSdk() => Run(Themes);

    [Benchmark]
    [BenchmarkCategory("Extract")]
    public int ExtractWithoutSdk() => Extract();

    private byte[] Run(Action<PowerPointDocument> flow) {
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(_deck, writable: false));
        flow(presentation);
        return presentation.ToBytes();
    }

    private int Extract() {
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(_deck, writable: false));
        return presentation.ExtractMarkdownChunks().Count();
    }

    private void Add(PowerPointDocument presentation) {
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddTextBox("Quarterly results", OfficeLength.Points(40), OfficeLength.Points(30), OfficeLength.Points(600), OfficeLength.Points(50));
        slide.AddImage(new MemoryStream(_image, writable: false), OfficeIMO.Drawing.OfficeImageFormat.Png,
            OfficeLength.Points(40), OfficeLength.Points(100), OfficeLength.Points(200), OfficeLength.Points(150));
        PowerPointTable table = slide.AddTable(4, 3, OfficeLength.Points(260), OfficeLength.Points(100), OfficeLength.Points(400), OfficeLength.Points(160));
        for (int row = 0; row < 4; row++) {
            for (int column = 0; column < 3; column++) table.GetCell(row, column).Text = row == 0 ? "Region " + column : (row * 100 + column).ToString();
        }
    }

    private static void Edit(PowerPointDocument presentation) {
        PowerPointTextBox box = presentation.Slides[3].TextBoxes.First();
        box.Text = "Edited title";
        presentation.ReplaceAll("point", "item");
        presentation.RemoveSlide(10);
        presentation.MoveSlide(20, 0);
    }

    // Rewrites and formats the text boxes of every slide: two paragraphs, run formatting, a colour, margins and auto-fit.
    private static void TextBoxes(PowerPointDocument presentation) {
        foreach (PowerPointSlide slide in presentation.Slides) {
            foreach (PowerPointTextBox box in slide.TextBoxes) {
                box.Text = "Summary\nDetails follow";
                box.Bold = true;
                box.FontSize = OfficeLength.Points(20);
                box.Color = OfficeColor.FromRgb(0x1F, 0x4E, 0x79);
                box.SetTextMargins(OfficeLength.Points(6), OfficeLength.Points(3), OfficeLength.Points(6), OfficeLength.Points(3));
                box.TextAutoFit = PowerPointTextAutoFit.Shape;
                box.Paragraphs[1].AddText(" and more").Italic = true;
            }
        }
    }

    // Restyles every shape: a fill with transparency, an outline colour and width, a shadow and soft edges.
    private static void Appearance(PowerPointDocument presentation) {
        foreach (PowerPointSlide slide in presentation.Slides) {
            foreach (PowerPointShape shape in slide.Shapes) {
                if (shape is not (PowerPointAutoShape or PowerPointTextBox)) continue;
                shape.FillColor = OfficeColor.FromRgb(0xDE, 0xEB, 0xF7);
                shape.FillTransparency = 20;
                shape.OutlineColor = OfficeColor.FromRgb(0x1F, 0x4E, 0x79);
                shape.OutlineWidth = OfficeLength.Points(1.5);
                shape.SetShadow(OfficeColor.FromRgb(0, 0, 0), transparencyPercent: 60);
                shape.SetSoftEdges(OfficeLength.Points(1));
            }
        }
    }

    // Adds a table to every slide and builds it out: a bold, filled header row with a border, body text, a merged
    // range, an added row and widths shared out by ratio.
    private static void Tables(PowerPointDocument presentation) {
        foreach (PowerPointSlide slide in presentation.Slides) {
            PowerPointTable table = slide.AddTable(4, 3, OfficeLength.Points(40), OfficeLength.Points(300), OfficeLength.Points(480), OfficeLength.Points(160));
            for (int column = 0; column < 3; column++) {
                PowerPointTableCell header = table.GetCell(0, column);
                header.Text = "Region " + column;
                header.Bold = true;
                header.FillColor = OfficeColor.FromRgb(0x1F, 0x4E, 0x79);
                header.Color = OfficeColor.FromRgb(0xFF, 0xFF, 0xFF);
                header.SetBorders(PowerPointTableCellBorders.Bottom, OfficeColor.FromRgb(0, 0, 0), OfficeLength.Points(1));
            }
            for (int row = 1; row < 4; row++) {
                for (int column = 0; column < 3; column++) table.GetCell(row, column).Text = (row * 100 + column).ToString(System.Globalization.CultureInfo.InvariantCulture);
            }
            table.MergeCells(1, 0, 2, 0);
            table.AddRow().Cells[0].Text = "Total";
            table.SetColumnWidthsByRatio(2, 1, 1);
        }
    }

    // Writes two lines of speaker notes on every slide and reads them back.
    private static void Notes(PowerPointDocument presentation) {
        int index = 0;
        foreach (PowerPointSlide slide in presentation.Slides) {
            slide.Notes.Text = "Notes for slide " + index++ + "\nKey point to mention";
            if (!slide.Notes.TryGetText(out _)) throw new InvalidOperationException("The notes were not written.");
        }
    }

    // Lists the layouts and reads every layout's placeholders and every slide's layout, then adds a band and a notice to
    // the master and a logo to a layout.
    private void Layouts(PowerPointDocument presentation) {
        int count = 0;
        foreach (PowerPointSlideLayoutInfo info in presentation.GetSlideLayouts()) count += info.Name.Length;
        foreach (PowerPointSlideMaster master in presentation.SlideMasters) {
            foreach (PowerPointSlideLayout layout in master.Layouts) {
                foreach (PowerPointTextBox placeholder in layout.Placeholders) count += placeholder.PlaceholderType.HasValue ? 1 : 0;
            }
        }
        foreach (PowerPointSlide slide in presentation.Slides) count += slide.GetLayoutPlaceholders().Count + (slide.Layout?.Name.Length ?? 0);
        if (count == 0) throw new InvalidOperationException("The deck has no layouts to read.");
        PowerPointSlideMaster first = presentation.SlideMasters[0];
        first.AddShape(OfficeIMO.Drawing.OfficePresetShapeType.Rectangle, OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(960), OfficeLength.Points(8), "Band");
        first.AddTextBox("Confidential", OfficeLength.Points(20), OfficeLength.Points(510), OfficeLength.Points(200), OfficeLength.Points(20));
        first.Layouts[first.Layouts.Count - 1].AddImage(new MemoryStream(_image, writable: false), OfficeIMO.Drawing.OfficeImageFormat.Png,
            OfficeLength.Points(860), OfficeLength.Points(10), OfficeLength.Points(80), OfficeLength.Points(60));
    }

    // Reads the theme name, colours, fonts and table styles, then rebrands the colours, fonts and name of every master.
    private void Themes(PowerPointDocument presentation) {
        int count = presentation.ThemeName.Length + presentation.TableStyles.Count;
        for (int index = 0; index < presentation.SlideMasters.Count; index++) {
            count += presentation.GetThemeColors(index).Count;
            PowerPointThemeFontSet fonts = presentation.GetThemeFonts(index);
            count += (fonts.MajorLatin?.Length ?? 0) + (fonts.MinorLatin?.Length ?? 0);
        }
        if (count == 0) throw new InvalidOperationException("The deck has no theme to read.");
        presentation.SetThemeColorsForAllMasters(new Dictionary<PowerPointThemeColor, string> {
            [PowerPointThemeColor.Accent1] = "1F4E79",
            [PowerPointThemeColor.Accent2] = "C55A11",
            [PowerPointThemeColor.Hyperlink] = "0563C1"
        });
        presentation.SetThemeFontsForAllMasters(new PowerPointThemeFontSet("Segoe UI Semibold", "Segoe UI", null, null, null, null));
        presentation.SetThemeNameForAllMasters("Brand");
    }

    private void Check(Action<PowerPointDocument> flow, string? compareParts = null) {
        byte[] saved = Run(flow);
        using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
        if (reopened.Slides.Count != Slides)
            throw new InvalidOperationException("The flow did not preserve the slide count.");
        if (compareParts != null && string.IsNullOrEmpty(PartsXml(saved, compareParts)))
            throw new InvalidOperationException("The flow did not write the expected parts.");
    }

    private void CheckExtract() {
        if (ExtractWithoutSdk() == 0) throw new InvalidOperationException("Extraction found no text.");
    }

    public static int RunMeasurements(int rounds, ISet<string> uncheckedFlows) {
        var benchmark = new PowerPointWithoutSdkFlowBenchmarks { Slides = 200, UncheckedFlows = uncheckedFlows };
        benchmark.Setup();
        return Measure(rounds, new (string Name, Func<object> Work)[] {
            ("Add", benchmark.AddWithoutSdk),
            ("Edit", benchmark.EditWithoutSdk),
            ("TextBoxes", benchmark.TextBoxesWithoutSdk),
            ("Appearance", benchmark.AppearanceWithoutSdk),
            ("Tables", benchmark.TablesWithoutSdk),
            ("Notes", benchmark.NotesWithoutSdk),
            ("Layouts", benchmark.LayoutsWithoutSdk),
            ("Themes", benchmark.ThemesWithoutSdk),
            ("Extract", () => benchmark.ExtractWithoutSdk())
        });
    }

    internal static int Measure(int rounds, IEnumerable<(string Name, Func<object> Work)> flows) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(rounds);
        Console.WriteLine("Flow        | Median time | Median allocation");
        foreach ((string name, Func<object> work) in flows) {
            var times = new List<double>();
            var bytes = new List<double>();
            for (int round = -10; round < rounds; round++) {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                long allocated = GC.GetAllocatedBytesForCurrentThread();
                long started = System.Diagnostics.Stopwatch.GetTimestamp();
                _ = work();
                double elapsed = (System.Diagnostics.Stopwatch.GetTimestamp() - started) * 1000D / System.Diagnostics.Stopwatch.Frequency;
                long used = GC.GetAllocatedBytesForCurrentThread() - allocated;
                if (round < 0) continue;
                times.Add(elapsed);
                bytes.Add(used);
            }
            Console.WriteLine(FormattableString.Invariant($"{name,-11} | {Median(times),8:F2} ms | {Median(bytes) / 1048576D,8:F2} MB"));
        }
        return 0;
    }

    private static double Median(List<double> values) {
        values.Sort();
        return values.Count == 0 ? 0D : values.Count % 2 == 1 ? values[values.Count / 2] : (values[values.Count / 2 - 1] + values[values.Count / 2]) / 2D;
    }

    // A gradient photo-sized PNG, so the image part has realistic weight.
    private static byte[] CreateImage(int width, int height) {
        byte[] rgba = new byte[width * height * 4];
        for (int y = 0; y < height; y++) {
            for (int x = 0; x < width; x++) {
                int offset = (y * width + x) * 4;
                rgba[offset] = (byte)(x * 255 / width);
                rgba[offset + 1] = (byte)(y * 255 / height);
                rgba[offset + 2] = 128;
                rgba[offset + 3] = 255;
            }
        }
        return OfficeIMO.Drawing.OfficePngWriter.EncodeRgba(width, height, rgba);
    }

    private static string PartsXml(byte[] package, string prefix) {
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(package, writable: false));
        var builder = new System.Text.StringBuilder();
        foreach (System.IO.Compression.ZipArchiveEntry entry in archive.Entries
                     .Where(entry => entry.FullName.StartsWith(prefix, StringComparison.Ordinal) && entry.FullName.EndsWith(".xml", StringComparison.Ordinal))
                     .OrderBy(entry => entry.FullName, StringComparer.Ordinal)) {
            using Stream stream = entry.Open();
            System.Xml.Linq.XElement root = System.Xml.Linq.XElement.Load(stream);
            foreach (System.Xml.Linq.XElement element in root.DescendantsAndSelf()) {
                System.Xml.Linq.XAttribute[] attributes = element.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration)
                    .OrderBy(attribute => attribute.Name.ToString(), StringComparer.Ordinal).ToArray();
                element.RemoveAttributes();
                element.Add(attributes);
            }
            builder.Append(entry.FullName).Append('\n').Append(root.ToString(System.Xml.Linq.SaveOptions.DisableFormatting)).Append('\n');
        }
        return builder.ToString();
    }


}
