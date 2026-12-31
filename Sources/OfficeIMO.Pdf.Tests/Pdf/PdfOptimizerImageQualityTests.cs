using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfOptimizerImageQualityTests {
    private const string Rgb = "/ColorSpace /DeviceRGB /BitsPerComponent 8";

    [Fact]
    public void QualityLevelsReduceAPhotoToItsPrintedResolutionAndKeepItsLook() {
        // 600 pixels over 2 inches is 300 DPI.
        byte[] source = Build(new[] { "q 144 0 0 144 0 0 cm /Im1 Do Q" }, Photo(600));

        PdfOptimizationActionResult medium = PdfDocument.Load(source).Optimization.Apply(new PdfOptimizationOptions { ImageQuality = PdfImageQuality.Medium });
        PdfOptimizationActionResult low = PdfDocument.Load(source).Optimization.Apply(new PdfOptimizationOptions { ImageQuality = PdfImageQuality.Low });

        Assert.Equal((300, 300), ImageSize(medium.Bytes));
        Assert.Equal((220, 220), ImageSize(low.Bytes));
        Assert.True(low.OptimizedLengthBytes < medium.OptimizedLengthBytes && medium.OptimizedLengthBytes < source.Length / 4);
        Assert.Equal((150, 110), (medium.ImageDpi, low.ImageDpi));
        Assert.Null(medium.TargetSizeReached);
        Assert.True(medium.PreservationReport.IsPreserved);
        Assert.InRange(AverageDifference(source, medium.Bytes), 0, 3);
        Assert.InRange(AverageDifference(source, low.Bytes), 0, 5);
    }

    [Fact]
    public void ASharedImageKeepsThePixelsItsLargestUseNeeds() {
        byte[] source = Build(new[] { "q 72 0 0 72 0 0 cm /Im1 Do Q", "q 216 0 0 216 0 0 cm /Im1 Do Q" }, Photo(600));

        PdfOptimizationActionResult result = PdfDocument.Load(source).Optimization.Apply(new PdfOptimizationOptions { ImageQuality = PdfImageQuality.Medium });

        Assert.Equal((450, 450), ImageSize(result.Bytes));
    }

    [Fact]
    public void LettersDrawingsAndTransparencyStaySharp() {
        // The one-bit scan and the drawing have hard edges, and the mask cuts a photo to a disc.
        byte[] bits = Bits(800), drawing = Drawing(400), alpha = Disc(300);
        byte[] bilevel = Build(new[] { "q 144 0 0 144 0 0 cm /Im1 Do Q" },
            new TestImage(800, "/ColorSpace /DeviceGray /BitsPerComponent 1", bits));
        byte[] graphic = Build(new[] { "q 72 0 0 72 0 0 cm /Im1 Do Q" }, new TestImage(400, Rgb, drawing));
        byte[] masked = Build(new[] { "0 0.4 0 rg 0 0 144 144 re f q 144 0 0 144 0 0 cm /Im1 Do Q" }, Photo(300) with { Alpha = alpha });
        var low = new PdfOptimizationOptions { ImageQuality = PdfImageQuality.Low };

        PdfOptimizationActionResult bilevelResult = PdfDocument.Load(bilevel).Optimization.Apply(low);
        PdfOptimizationActionResult graphicResult = PdfDocument.Load(graphic).Optimization.Apply(low);
        PdfOptimizationActionResult maskedResult = PdfDocument.Load(masked).Optimization.Apply(low);

        Assert.Contains(bilevelResult.Actions, action => action.Kind == "RecompressImage");
        Assert.Null(bilevelResult.ImageDpi);
        Assert.Equal(0, AverageDifference(bilevel, bilevelResult.Bytes));
        Assert.Contains(graphicResult.SkippedActions, action => action.Reason == "Graphic");
        Assert.Equal(0, AverageDifference(graphic, graphicResult.Bytes));
        Assert.Equal(2, maskedResult.Actions.Count(action => action.Kind == "RecompressImage"));
        Assert.InRange(AverageDifference(masked, maskedResult.Bytes), 0, 5);
    }

    [Theory]
    [InlineData("/ColorSpace /DeviceCMYK /BitsPerComponent 8", 4)]
    [InlineData("/ColorSpace [/CalRGB << /WhitePoint [0.95 1 1.09] /Gamma [2.2 2.2 2.2] >>] /BitsPerComponent 8", 3)]
    [InlineData("/ColorSpace [/Separation /Spot /DeviceCMYK << /FunctionType 2 /Domain [0 1] /C0 [0 0 0 0] /C1 [0 0.8 0.9 0.1] /N 1 >>] /BitsPerComponent 8", 1)]
    public void ImagesKeepTheirColorSpace(string colorSpace, int components) {
        byte[] source = Build(new[] { "q 72 0 0 72 0 0 cm /Im1 Do Q" }, new TestImage(400, colorSpace, PhotoSamples(400, components)));

        PdfOptimizationActionResult result = PdfDocument.Load(source).Optimization.Apply(new PdfOptimizationOptions { ImageQuality = PdfImageQuality.Medium });

        Assert.Equal((150, 150), ImageSize(result.Bytes));
        Assert.Contains("/DCTDecode", PdfEncoding.Latin1GetString(result.Bytes), StringComparison.Ordinal);
        Assert.Contains(colorSpace.Split(' ')[1].TrimStart('[', '/'), PdfEncoding.Latin1GetString(result.Bytes), StringComparison.Ordinal);
        // The image covers a sixteenth of the page and the rest is equal, so this is the difference within the image.
        Assert.InRange(AverageDifference(source, result.Bytes) * 16D, 0, 5);
    }

    [Fact]
    public void ATargetSizeKeepsTheBestQualityThatFitsAndSaysWhenNoneDoes() {
        byte[] source = Build(new[] { "q 288 0 0 288 0 0 cm /Im1 Do Q" }, Photo(1200));
        PdfOptimizationActionResult Apply(long target) => PdfDocument.Load(source).Optimization.Apply(new PdfOptimizationOptions { TargetSizeBytes = target });
        long high = PdfDocument.Load(source).Optimization.Apply(new PdfOptimizationOptions { ImageQuality = PdfImageQuality.High }).OptimizedLengthBytes;

        PdfOptimizationActionResult generous = Apply(source.Length);
        PdfOptimizationActionResult fitting = Apply(high);
        PdfOptimizationActionResult tighter = Apply(high - 1);
        PdfOptimizationActionResult impossible = Apply(500);

        Assert.True(generous.TargetSizeReached);
        Assert.Null(generous.ImageDpi);
        Assert.Equal((true, 220, high), (fitting.TargetSizeReached, fitting.ImageDpi, fitting.OptimizedLengthBytes));
        Assert.True(tighter.TargetSizeReached);
        Assert.InRange(tighter.OptimizedLengthBytes, 1, high - 1);
        Assert.False(impossible.TargetSizeReached);
        Assert.True(impossible.OptimizedLengthBytes < tighter.OptimizedLengthBytes);
        Assert.Contains(impossible.Actions, action => action.Kind == "RecompressImage");
    }

    [Fact]
    public void AnImageIsKeptWhenItsNewDictionaryWouldOutweighTheSaving() {
        // Group 4 needs fewer bytes for the pixels, but more for the parameters that describe them.
        byte[] source = Build(new[] { "q 9 0 0 9 0 0 cm /Im1 Do Q" }, new TestImage(8, "/ColorSpace /DeviceGray /BitsPerComponent 1", Enumerable.Repeat((byte)255, 8).ToArray()));

        PdfOptimizationActionResult result = PdfDocument.Load(source).Optimization.Apply(new PdfOptimizationOptions { TargetSizeBytes = 1, KeepOriginalWhenNotSmaller = false });

        Assert.False(result.TargetSizeReached);
        Assert.Contains(result.SkippedActions, action => action.Kind == "RecompressImage" && action.Reason == "NotSmaller");
    }

    [Fact]
    public void AnOutputLimitBelowTheTargetIsSearchedForToo() {
        byte[] source = Build(new[] { "q 144 0 0 144 0 0 cm /Im1 Do Q" }, Photo(600));
        PdfDocument document = PdfDocument.Load(source);
        long high = PdfDocument.Load(source).Optimization.Apply(new PdfOptimizationOptions { ImageQuality = PdfImageQuality.High }).OptimizedLengthBytes;
        var options = new PdfOptimizationOptions { TargetSizeBytes = source.Length, MaxOutputBytes = high - 1 };

        PdfOptimizationEstimate estimate = document.Optimization.Estimate(options);
        PdfOptimizationActionResult result = document.Optimization.Apply(options);

        Assert.True(result.TargetSizeReached);
        Assert.InRange(result.OptimizedLengthBytes, 1, high - 1);
        Assert.Equal(result.OptimizedLengthBytes, estimate.EstimatedLengthBytes);
        Assert.Throws<InvalidOperationException>(() => PdfDocument.Load(source).Optimization.Apply(new PdfOptimizationOptions { TargetSizeBytes = 500, MaxOutputBytes = 500 }));
    }

    [Fact]
    public void AnEstimateMatchesApplyWhenTheOriginalIsKept() {
        byte[] source = PdfDocument.Load(Build(new[] { "0 0 10 10 re f" })).Optimization.Apply().Bytes;

        Assert.Equal(source.Length, PdfDocument.Load(source).Optimization.Estimate().EstimatedLengthBytes);
        Assert.Equal(source.Length, PdfDocument.Load(source).Optimization.Estimate(new PdfOptimizationOptions { MaxOutputBytes = source.Length }).EstimatedLengthBytes);
    }

    [Theory]
    [InlineData(2, true)]
    [InlineData(9, false)]
    public void AnEstimateIsExactForFewImagesAndBoundsTheOthers(int imageCount, bool exact) {
        TestImage[] images = Enumerable.Range(0, imageCount).Select(index => Photo(300, seed: index + 1)).ToArray();
        string content = string.Concat(Enumerable.Range(1, imageCount).Select(index => "q 72 0 0 72 " + index * 10 + " 0 cm /Im" + index + " Do Q\n"));
        byte[] source = Build(new[] { content }, images);
        var options = new PdfOptimizationOptions { ImageQuality = PdfImageQuality.Medium };
        PdfDocument document = PdfDocument.Load(source);

        PdfOptimizationEstimate estimate = document.Optimization.Estimate(options);

        Assert.Equal(source, document.ToBytes());
        long actual = document.Optimization.Apply(options).OptimizedLengthBytes;
        Assert.Equal(exact, estimate.IsExact);
        if (exact) Assert.Equal(actual, estimate.EstimatedLengthBytes);
        Assert.InRange(estimate.EstimatedLengthBytes, actual * 0.9, actual * 1.1);
        Assert.InRange(estimate.EstimatedLengthBytes, estimate.MinimumLengthBytes, estimate.MaximumLengthBytes);
    }

    [Fact]
    public void ProgressCountsImagesAndCancellationStopsBetweenThem() {
        byte[] source = Build(new[] { "q 72 0 0 72 0 0 cm /Im1 Do Q q 72 0 0 72 72 0 cm /Im2 Do Q" }, Photo(300, seed: 1), Photo(300, seed: 2));
        using var cancellation = new CancellationTokenSource();
        var reports = new List<OfficeProgress>();
        var options = new PdfOptimizationOptions {
            ImageQuality = PdfImageQuality.Low,
            Progress = new InlineProgress(value => { reports.Add(value); cancellation.Cancel(); })
        };
        PdfDocument document = PdfDocument.Load(source);

        Assert.ThrowsAny<OperationCanceledException>(() => document.Optimization.Apply(options, cancellation.Token));

        Assert.Single(reports);
        Assert.Equal(source, document.ToBytes());
    }

    private sealed class InlineProgress(Action<OfficeProgress> report) : IProgress<OfficeProgress> {
        public void Report(OfficeProgress value) => report(value);
    }

    private sealed record TestImage(int Size, string Format, byte[] Samples, byte[]? Alpha = null);

    private static TestImage Photo(int size, int seed = 7) => new(size, Rgb, PhotoSamples(size, 3, seed));

    /// <summary>Smooth light with a little noise, as a camera or scanner records it.</summary>
    private static byte[] PhotoSamples(int size, int components, int seed = 7) {
        var random = new Random(seed);
        var samples = new byte[size * size * components];
        for (int y = 0, index = 0; y < size; y++) {
            for (int x = 0; x < size; x++) {
                for (int component = 0; component < components; component++, index++) {
                    double wave = Math.Sin((x * (component + 1) + seed * 20) * 6D / size) * Math.Cos(y * 5D / size);
                    samples[index] = (byte)(110 + wave * 70 + random.Next(-6, 7));
                }
            }
        }
        return samples;
    }

    private static byte[] Drawing(int size) {
        var samples = new byte[size * size * 3];
        for (int index = 0; index < size * size; index++) {
            int x = index % size, y = index / size;
            samples[index * 3] = samples[index * 3 + 1] = (byte)((x / 7 + y / 11) % 2 == 0 ? 255 : 20);
            samples[index * 3 + 2] = 200;
        }
        return samples;
    }

    private static byte[] Bits(int size) {
        // Curved shapes that never repeat, as scanned letters do not.
        var samples = new byte[size / 8 * size];
        for (int y = 0; y < size; y++) {
            for (int x = 0; x < size; x++) {
                if (Math.Sin(x / 7.3D + Math.Sin(y / 23D) * 3D) + Math.Sin(y / 9.1D + Math.Sin(x / 31D) * 2D) < 0.6D) samples[y * (size / 8) + x / 8] |= (byte)(0x80 >> x % 8);
            }
        }
        return samples;
    }

    private static byte[] Disc(int size) {
        var samples = new byte[size * size];
        for (int index = 0; index < samples.Length; index++) {
            double x = index % size - size / 2D, y = index / size - size / 2D;
            samples[index] = (byte)Math.Max(0D, Math.Min(255D, (size / 2D - Math.Sqrt(x * x + y * y)) * 20D));
        }
        return samples;
    }

    private static (int Width, int Height) ImageSize(byte[] pdf) {
        PdfExtractedImage image = PdfDocument.Load(pdf).Images.Extract()[0];
        return (image.Width, image.Height);
    }

    private static double AverageDifference(byte[] expected, byte[] actual) {
        double worst = 0D;
        IReadOnlyList<PdfPageRenderResult> left = PdfPageImageRenderer.RenderPages(expected), right = PdfPageImageRenderer.RenderPages(actual);
        for (int page = 0; page < left.Count; page++) {
            byte[] first = OfficeRasterImageDecoder.Decode(left[page].Bytes!).GetPixels(), second = OfficeRasterImageDecoder.Decode(right[page].Bytes!).GetPixels();
            Assert.Equal(first.Length, second.Length);
            long total = 0L;
            for (int index = 0; index < first.Length; index++) total += Math.Abs(first[index] - second[index]);
            worst = Math.Max(worst, total / (double)first.Length);
        }
        return worst;
    }

    private static byte[] Build(string[] pageContents, params TestImage[] images) {
        using var output = new MemoryStream();
        var offsets = new List<long>();
        int firstPage = 3, firstImage = firstPage + pageContents.Length * 2;
        string resources = string.Concat(images.Select((_, index) => "/Im" + (index + 1) + " " + (firstImage + index * 2) + " 0 R "));
        Write("%PDF-1.7\n");
        Object("<< /Type /Catalog /Pages 2 0 R >>");
        Object("<< /Type /Pages /Count " + pageContents.Length + " /Kids [" + string.Join(" ", pageContents.Select((_, index) => firstPage + index * 2 + " 0 R")) + "] >>");
        for (int index = 0; index < pageContents.Length; index++) {
            Object("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 288 288] /Contents " + (firstPage + index * 2 + 1) + " 0 R /Resources << /XObject << " + resources + ">> >> >>");
            Object("<< /Length " + pageContents[index].Length + " >>", Encoding.ASCII.GetBytes(pageContents[index]));
        }
        for (int index = 0; index < images.Length; index++) {
            TestImage image = images[index];
            string size = "<< /Type /XObject /Subtype /Image /Width " + image.Size + " /Height " + image.Size + " ";
            Object(size + image.Format + (image.Alpha == null ? "" : " /SMask " + (firstImage + index * 2 + 1) + " 0 R") + " /Length " + image.Samples.Length + " >>", image.Samples);
            if (image.Alpha == null) Object("<< /Unused true >>");
            else Object(size + "/ColorSpace /DeviceGray /BitsPerComponent 8 /Length " + image.Alpha.Length + " >>", image.Alpha);
        }
        long xref = output.Position;
        Write("xref\n0 " + (offsets.Count + 1) + "\n0000000000 65535 f \n" + string.Concat(offsets.Select(offset => offset.ToString("0000000000") + " 00000 n \n")));
        Write("trailer\n<< /Size " + (offsets.Count + 1) + " /Root 1 0 R >>\nstartxref\n" + xref + "\n%%EOF\n");
        return output.ToArray();

        void Write(string text) {
            byte[] bytes = Encoding.ASCII.GetBytes(text);
            output.Write(bytes, 0, bytes.Length);
        }

        void Object(string dictionary, byte[]? stream = null) {
            offsets.Add(output.Position);
            Write(offsets.Count + " 0 obj\n" + dictionary + "\n");
            if (stream != null) {
                Write("stream\n");
                output.Write(stream, 0, stream.Length);
                Write("\nendstream\n");
            }
            Write("endobj\n");
        }
    }
}
