using BenchmarkDotNet.Attributes;
using ImageMagick;
using SkiaSharp;

namespace OfficeIMO.Drawing.Benchmarks.Comparisons;

/// <summary>Encodes one identical 512x512 RGBA buffer as lossless PNG.</summary>
// No [MemoryDiagnoser]: SkiaSharp and Magick.NET allocate in native memory, which BenchmarkDotNet does not measure.
public class ImagePngEncodeBenchmarks {
    private OfficeRasterImage _officeImage = null!;
    private SKBitmap _skiaImage = null!;
    private MagickImage _magickImage = null!;
#if NET10_0_OR_GREATER
    private global::OneImage.Image _oneImage = null!;
    private global::Meziantou.Framework.Imaging.Image<global::Meziantou.Framework.Imaging.Rgba32> _meziantou = null!;
#endif

    [GlobalSetup]
    public void Setup() {
        _officeImage = ImageBenchmarkCorpus.CreatePattern();
        byte[] rgba = _officeImage.GetPixels();
        _skiaImage = ImageComparisonAdapters.CreateSkiaBitmap(rgba, _officeImage.Width, _officeImage.Height);
        _magickImage = ImageComparisonAdapters.CreateMagickImage(rgba, _officeImage.Width, _officeImage.Height);
#if NET10_0_OR_GREATER
        _oneImage = OneImageComparisonAdapters.CreateImage(rgba, _officeImage.Width, _officeImage.Height);
        _meziantou = MeziantouImageComparisonAdapters.CreateImage(rgba, _officeImage.Width, _officeImage.Height);
        ImageComparisonValidation.ValidatePngEncode(_officeImage, OfficeIMO(), SkiaSharp(), MagickNET(),
            (ImageComparisonValidation.OneImageLibrary, OneImage()), (ImageComparisonValidation.MeziantouLibrary, Meziantou()));
#else
        ImageComparisonValidation.ValidatePngEncode(_officeImage, OfficeIMO(), SkiaSharp(), MagickNET());
#endif
    }

    [GlobalCleanup]
    public void Cleanup() {
        _skiaImage.Dispose();
        _magickImage.Dispose();
#if NET10_0_OR_GREATER
        _meziantou.Dispose();
#endif
    }

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public byte[] OfficeIMO() => ImageComparisonAdapters.EncodeOfficeImo(_officeImage);

    [Benchmark]
    [BenchmarkCategory("library:SkiaSharp", "case:Default")]
    public byte[] SkiaSharp() => ImageComparisonAdapters.EncodeSkia(_skiaImage);

    [Benchmark]
    [BenchmarkCategory("library:Magick.NET", "case:Default")]
    public byte[] MagickNET() => ImageComparisonAdapters.EncodeMagick(_magickImage);
#if NET10_0_OR_GREATER

    [Benchmark]
    [BenchmarkCategory("library:OneImage", "case:Default")]
    public byte[] OneImage() => OneImageComparisonAdapters.EncodePng(_oneImage);

    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Imaging", "case:Default")]
    public byte[] Meziantou() => MeziantouImageComparisonAdapters.EncodePng(_meziantou);
#endif
}
