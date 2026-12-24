using OfficeIMO.Internal;
using System.Diagnostics;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;
using OfficeIMO.Drawing;
using OfficeIMO.Word.Pdf;

namespace OfficeIMO;

public static partial class OfficeConverter {
    private static bool IsNativePair(OfficeConversionOptions options) {
        OfficeDocumentFormat source = FormatForExtension(Path.GetExtension(options.SourceName));
        return source is OfficeDocumentFormat.Word or OfficeDocumentFormat.Excel or OfficeDocumentFormat.PowerPoint
            && source == FormatForExtension(Path.GetExtension(options.TargetName));
    }

    private static async Task<OfficeConversionReport> ConvertNativeAsync(Stream source, Stream output,
        OfficeConversionOptions options, CancellationToken token, bool analyzeOnly = false) {
        if (options.Theme != null && FormatForExtension(Path.GetExtension(options.SourceName)) != OfficeDocumentFormat.Word)
            throw new NotSupportedException("A common Theme is supported by native Word conversions. Native Excel and PowerPoint conversions preserve their source styling.");
        if (options.Culture != null)
            throw new ArgumentException("Conversion between file formats of the same Office application keeps typed values, so it takes no culture.", nameof(OfficeOutputOptions.Culture));
        var timer = Stopwatch.StartNew();
        string directory = OfficeIMO.Core.Internal.OfficeTemporaryDirectory.Create("officeimo-native-conversion-");
        try {
            string inputDirectory = Directory.CreateDirectory(Path.Combine(directory, "source")).FullName;
            string outputDirectory = Directory.CreateDirectory(Path.Combine(directory, "target")).FullName;
            string inputPath = Path.Combine(inputDirectory, Path.GetFileName(options.SourceName!));
            string outputPath = Path.Combine(outputDirectory, Path.GetFileName(options.TargetName!));
            using (var captured = new FileStream(inputPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                await source.CopyToAsync(captured, 81920, token).ConfigureAwait(false);
            IEnumerable<OfficeConversionDiagnostic> diagnostics;
            try {
                switch (FormatForExtension(Path.GetExtension(inputPath))) {
                    case OfficeDocumentFormat.Word:
                        diagnostics = analyzeOnly
                            ? (await WordDocument.AnalyzeConversionAsync(inputPath, outputPath, WordNativeOptions(options), token).ConfigureAwait(false)).NativeDiagnostics
                            : (await WordDocument.ConvertAsync(inputPath, outputPath, WordNativeOptions(options), token).ConfigureAwait(false)).Report.NativeDiagnostics;
                        break;
                    case OfficeDocumentFormat.Excel:
                        diagnostics = analyzeOnly
                            ? (await ExcelDocument.AnalyzeConversionAsync(inputPath, outputPath, ExcelNativeOptions(options), token).ConfigureAwait(false)).NativeDiagnostics
                            : (await ExcelDocument.ConvertAsync(inputPath, outputPath, ExcelNativeOptions(options), token).ConfigureAwait(false)).Report.NativeDiagnostics;
                        break;
                    case OfficeDocumentFormat.PowerPoint:
                        diagnostics = analyzeOnly
                            ? (await PowerPointDocument.AnalyzeConversionAsync(inputPath, outputPath, PowerPointNativeOptions(options), token).ConfigureAwait(false)).NativeDiagnostics
                            : (await PowerPointDocument.ConvertAsync(inputPath, outputPath, PowerPointNativeOptions(options), token).ConfigureAwait(false)).Report.NativeDiagnostics;
                        break;
                    default: throw new NotSupportedException("Choose a supported native Office format pair.");
                }
            } catch (WordDocumentConversionException error) {
                throw new OfficeConversionException(error.Message, NativeReport(options, error.Result.Report.NativeDiagnostics, timer.Elapsed), error);
            } catch (ExcelDocumentConversionException error) {
                throw new OfficeConversionException(error.Message, NativeReport(options, error.Result.Report.NativeDiagnostics, timer.Elapsed), error);
            } catch (PowerPointDocumentConversionException error) {
                throw new OfficeConversionException(error.Message, NativeReport(options, error.Result.Report.NativeDiagnostics, timer.Elapsed), error);
            }
            var report = NativeReport(options, diagnostics, timer.Elapsed, itemsWritten: analyzeOnly ? 0 : 1);
            if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            if (analyzeOnly) return report;
            using var artifact = new FileStream(outputPath, FileMode.Open, FileAccess.Read, FileShare.Read);
            if (artifact.Length > options.MaxOutputBytes) throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The artifact exceeds the conversion output limit.", options.MaxOutputBytes);
            await artifact.CopyToAsync(output, 81920, token).ConfigureAwait(false);
            return report;
        } finally { Directory.Delete(directory, recursive: true); }
    }

    private static OfficeConversionReport NativeReport(OfficeConversionOptions options,
        IEnumerable<OfficeConversionDiagnostic> diagnostics, TimeSpan elapsed, long itemsWritten = 0) =>
        new(options.SourceName!, options.TargetName!, itemsWritten: itemsWritten, elapsed: elapsed, diagnostics: diagnostics.Select(d => new OfficeDiagnostic(
            d.Code, d.Severity switch {
                OfficeConversionDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                OfficeConversionDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                _ => OfficeDiagnosticSeverity.Information
            }, d.Message, d.SourceLocation, FormatForExtension(Path.GetExtension(options.SourceName)).ToString(), d.LossKind)));

    private static WordDocumentConversionOptions WordNativeOptions(OfficeConversionOptions settings) => new() {
        Theme = settings.Theme,
        LoadOptions = WordInputOptions(settings), SaveOptions = settings.WordSave,
        CompatibilityMode = settings.CompatibilityMode, EmbedSourceWhenLossy = settings.EmbedSourceWhenLossy,
        LossPolicy = settings.LossPolicy == OfficeLossPolicy.Fail ? OfficeConversionLossPolicy.Block : OfficeConversionLossPolicy.Allow,
        VisualFallbackRenderer = document => document.ToImages(WordVisualFallbackOptions(settings))
    };

    // Fallback pages are drawn with the fonts and resource policy the caller set for Word PDF output.
    // The image options own chart rendering, so it moves off the layout.
    private static WordImageExportOptions WordVisualFallbackOptions(OfficeConversionOptions settings) {
        if (settings.WordPdf == null) return new WordImageExportOptions { Format = OfficeImageExportFormat.Png };
        WordPdfExportOptions layout = settings.WordPdf.Clone();
        layout.LossPolicy = OfficeLossPolicy.Report;
        OfficeChartRenderOptions charts = layout.ChartRendering;
        layout.ChartRendering = new OfficeChartRenderOptions();
        return new WordImageExportOptions { Format = OfficeImageExportFormat.Png, LayoutOptions = layout, ChartRendering = charts };
    }

    private static ExcelDocumentConversionOptions ExcelNativeOptions(OfficeConversionOptions settings) => new() {
        LoadOptions = ExcelInputOptions(settings), SaveOptions = settings.ExcelSave,
        CompatibilityMode = settings.CompatibilityMode, EmbedSourceWhenLossy = settings.EmbedSourceWhenLossy,
        LossPolicy = settings.LossPolicy == OfficeLossPolicy.Fail ? OfficeConversionLossPolicy.Block : OfficeConversionLossPolicy.Allow,
        VisualFallbackMaxColumns = settings.VisualFallbackMaxColumns, VisualFallbackMaxRows = settings.VisualFallbackMaxRows
    };

    private static PowerPointDocumentConversionOptions PowerPointNativeOptions(OfficeConversionOptions settings) => new() {
        LoadOptions = PowerPointInputOptions(settings), SaveOptions = settings.PowerPointSave,
        CompatibilityMode = settings.CompatibilityMode, EmbedSourceWhenLossy = settings.EmbedSourceWhenLossy,
        LossPolicy = settings.LossPolicy == OfficeLossPolicy.Fail ? OfficeConversionLossPolicy.Block : OfficeConversionLossPolicy.Allow
    };

    internal static WordLoadOptions WordInputOptions(OfficeConversionOptions settings) {
        WordLoadOptions options = settings.WordLoad?.Snapshot() ?? new();
        options.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;
        options.Password ??= settings.SourcePassword;
        options.MaxInputBytes = Math.Min(options.MaxInputBytes, settings.MaxInputBytes);
        options.PackageSecurity = LimitPackage(options.PackageSecurity, settings);
        options.PackageOptions = LimitXml(options.PackageOptions, settings);
        options.ReportUnsupportedContent = true;
        return options;
    }

    internal static ExcelLoadOptions ExcelInputOptions(OfficeConversionOptions settings) {
        ExcelLoadOptions options = settings.ExcelLoad?.Snapshot() ?? new();
        options.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;
        options.Password ??= settings.SourcePassword;
        options.MaxInputBytes = Math.Min(options.MaxInputBytes, settings.MaxInputBytes);
        options.PackageSecurity = LimitPackage(options.PackageSecurity, settings);
        options.PackageOptions = LimitXml(options.PackageOptions, settings);
        options.ReportUnsupportedContent = true;
        return options;
    }

    internal static PowerPointLoadOptions PowerPointInputOptions(OfficeConversionOptions settings) {
        PowerPointLoadOptions options = settings.PowerPointLoad?.Snapshot() ?? new();
        options.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;
        options.Password ??= settings.SourcePassword;
        options.MaxInputBytes = Math.Min(options.MaxInputBytes, settings.MaxInputBytes);
        options.PackageSecurity = LimitPackage(options.PackageSecurity, settings);
        options.PackageOptions = LimitXml(options.PackageOptions, settings);
        options.ReportUnsupportedContent = true;
        return options;
    }

    private static OfficePackageSecurityOptions LimitPackage(OfficePackageSecurityOptions? policy, OfficeConversionOptions settings) {
        var copy = policy?.Snapshot() ?? OfficePackageSecurityOptions.SecureDefaults;
        copy.MaxPackageBytes = Math.Min(copy.MaxPackageBytes, settings.MaxInputBytes);
        copy.MaxXmlCharactersInPart = Math.Min(copy.MaxXmlCharactersInPart, settings.MaxXmlCharactersInPart);
        return copy;
    }

    private static OfficeOpenXmlPackageOptions LimitXml(OfficeOpenXmlPackageOptions? options, OfficeConversionOptions settings) {
        var copy = options?.Snapshot() ?? new();
        copy.MaxCharactersInPart = Math.Min(copy.MaxCharactersInPart <= 0 ? long.MaxValue : copy.MaxCharactersInPart, settings.MaxXmlCharactersInPart);
        return copy;
    }
}
