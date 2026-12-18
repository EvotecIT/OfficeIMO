using OfficeIMO.Drawing;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Write;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    private const string ExcelCellRasterFallbackArtifact = "worksheet:palette-quantized-cell-raster";

    private sealed class ExcelVisualFallbackSheet {
        internal ExcelVisualFallbackSheet(string name, bool hidden, OfficeImageExportResult image) {
            Name = name;
            Hidden = hidden;
            Image = image;
        }

        internal string Name { get; }
        internal bool Hidden { get; }
        internal OfficeImageExportResult Image { get; }
    }

    private sealed class ExcelVisualFallbackPlan {
        internal ExcelVisualFallbackPlan(
            IReadOnlyList<ExcelVisualFallbackSheet> sheets,
            bool embedSource,
            string nativeFailure) {
            Sheets = sheets;
            EmbedSource = embedSource;
            NativeFailure = nativeFailure;
        }

        internal IReadOnlyList<ExcelVisualFallbackSheet> Sheets { get; }
        internal bool EmbedSource { get; }
        internal string NativeFailure { get; }
    }

    private static ExcelVisualFallbackPlan? PlanExcelVisualFallback(
        ExcelDocument document,
        OfficeFormatDescriptor destinationFormat,
        OfficeCompatibilityMode mode,
        ExcelDocumentConversionOptions options,
        bool allowsLoss,
        List<OfficeConversionDiagnostic> diagnostics) {
        if (!IsBoundedNativeBinaryDestination(destinationFormat)) return null;
        ValidateVisualFallbackDimensions(options);

        bool permitsVisualFallback = mode is OfficeCompatibilityMode.PreferVisual
            or OfficeCompatibilityMode.BestEffort
            or OfficeCompatibilityMode.PreservationOnly;
        // Modes with a visual fallback probe strictly, so anything the writer can't hold still selects that fallback.
        // The others probe with omissions on: the editable workbook is written without that content when loss is allowed,
        // and every omission is listed when it isn't.
        IReadOnlyList<OfficeDiagnostic> omitted;
        try {
            omitted = ProbeNativeBinaryWriter(document, destinationFormat, collectOmissions: !permitsVisualFallback);
        } catch (Exception exception) when (exception is NotSupportedException or OfficeConversionException) {
            return PlanVisualFallback(exception.Message);
        }
        foreach (OfficeDiagnostic finding in omitted) {
            bool approximated = finding.LossKind == OfficeConversionLossKind.Approximation;
            diagnostics.Add(new OfficeConversionDiagnostic(
                finding.Code,
                OfficeConversionDiagnosticCategory.DataLoss,
                allowsLoss ? OfficeConversionDiagnosticSeverity.Warning : OfficeConversionDiagnosticSeverity.Error,
                finding.Message,
                representsDataLoss: true,
                !allowsLoss ? OfficeCompatibilityState.Blocked
                    : approximated ? OfficeCompatibilityState.Approximated : OfficeCompatibilityState.Dropped,
                OfficeCompatibilityImpacts.Semantic | OfficeCompatibilityImpacts.Visual,
                sourceLocation: finding.Location));
        }
        return null;

        ExcelVisualFallbackPlan? PlanVisualFallback(string reason) {
            if (!permitsVisualFallback) {
                diagnostics.Add(new OfficeConversionDiagnostic(
                    "excel-binary-writer-unsupported",
                    OfficeConversionDiagnosticCategory.DestinationFormat,
                    OfficeConversionDiagnosticSeverity.Error,
                    reason,
                    representsDataLoss: false,
                    OfficeCompatibilityState.Blocked,
                    OfficeCompatibilityImpacts.Semantic | OfficeCompatibilityImpacts.Visual
                        | OfficeCompatibilityImpacts.Editability));
                return null;
            }

            var rendered = new List<ExcelVisualFallbackSheet>();
            var rejected = new List<OfficeDiagnostic>();
            foreach (ExcelSheet sheet in document.Sheets) {
                OfficeImageExportResult image = sheet.ToImage(
                    new ExcelImageExportOptions {
                        Format = OfficeImageExportFormat.Png,
                        BackgroundColor = OfficeColor.White,
                        ConditionalFormattingDate = new DateTime(2000, 1, 1),
                        HeaderFooterDateTime = new DateTime(2000, 1, 1)
                    });
                // A visual fallback is only acceptable when the renderer neither omitted nor failed to draw anything.
                rejected.AddRange(image.Diagnostics.Where(item => item.Severity == OfficeDiagnosticSeverity.Error ||
                    item.LossKind is OfficeConversionLossKind.Omission or OfficeConversionLossKind.Failure));
                rendered.Add(new ExcelVisualFallbackSheet(sheet.Name, sheet.Hidden, image));
            }
            IReadOnlyList<ExcelVisualFallbackSheet> sheets = rendered.AsReadOnly();
            if (rejected.Count > 0) {
                string codes = string.Join(", ", rejected
                    .Select(item => item.Code)
                    .Distinct(StringComparer.Ordinal)
                    .Take(8));
                diagnostics.Add(new OfficeConversionDiagnostic(
                    "excel-binary-writer-visual-fallback-unavailable",
                    OfficeConversionDiagnosticCategory.DestinationFormat,
                    OfficeConversionDiagnosticSeverity.Error,
                    $"Native binary output is unsupported and the worksheet renderer has omissions ({codes}). Native writer: {reason}",
                    representsDataLoss: false,
                    OfficeCompatibilityState.Blocked,
                    OfficeCompatibilityImpacts.Semantic | OfficeCompatibilityImpacts.Visual));
                return null;
            }

            if (sheets.Count == 0) {
                diagnostics.Add(new OfficeConversionDiagnostic(
                    "excel-binary-writer-visual-fallback-unavailable",
                    OfficeConversionDiagnosticCategory.DestinationFormat,
                    OfficeConversionDiagnosticSeverity.Error,
                    "Native binary output is unsupported and the visual fallback found no worksheets to render. Native writer: " + reason,
                    representsDataLoss: false,
                    OfficeCompatibilityState.Blocked,
                    OfficeCompatibilityImpacts.Semantic | OfficeCompatibilityImpacts.Visual));
                return null;
            }

            diagnostics.Add(new OfficeConversionDiagnostic(
                "excel-binary-writer-cell-raster-fallback",
                OfficeConversionDiagnosticCategory.DataLoss,
                OfficeConversionDiagnosticSeverity.Warning,
                $"The workbook is represented by {sheets.Count} palette-quantized cell-raster worksheet(s) because the native binary writer rejected part of the editable model. {reason}",
                representsDataLoss: true,
                OfficeCompatibilityState.Rasterized,
                OfficeCompatibilityImpacts.Semantic | OfficeCompatibilityImpacts.Visual
                    | OfficeCompatibilityImpacts.Behavioral | OfficeCompatibilityImpacts.Editability,
                fallbackArtifact: ExcelCellRasterFallbackArtifact));

            bool embedSource = options.EmbedSourceWhenLossy
                || mode == OfficeCompatibilityMode.PreservationOnly;
            AddExcelSourceCarrierDiagnostic(
                diagnostics,
                embedSource,
                document.HasVbaProject,
                visualFallback: true);
            return new ExcelVisualFallbackPlan(sheets, embedSource, reason);
        }
    }

    private static bool IsBoundedNativeBinaryDestination(OfficeFormatDescriptor destinationFormat) =>
        string.Equals(destinationFormat.Extension, ".xls", StringComparison.Ordinal)
        || string.Equals(destinationFormat.Extension, ".xlsb", StringComparison.Ordinal);

    /// <summary>
    /// Writes the workbook to memory and returns what the native writer leaves out. It throws when no valid file can be
    /// written at all, and, without <paramref name="collectOmissions"/>, at the first content the writer can't hold.
    /// </summary>
    private static IReadOnlyList<OfficeDiagnostic> ProbeNativeBinaryWriter(
        ExcelDocument document,
        OfficeFormatDescriptor destinationFormat,
        bool collectOmissions) {
        bool xls = string.Equals(destinationFormat.Extension, ".xls", StringComparison.Ordinal);
        using ExcelBinaryWriteLoss? loss = collectOmissions ? ExcelBinaryWriteLoss.BeginProbe(document, xlsb: !xls) : null;
        if (xls) {
            _ = LegacyXlsWriter.WriteWorkbook(document);
        } else {
            using var output = new MemoryStream();
            XlsbNewPackageWriter.Write(document, output);
        }
        return loss?.Findings ?? Array.Empty<OfficeDiagnostic>();
    }

    private static void ValidateVisualFallbackDimensions(ExcelDocumentConversionOptions options) {
        if (options.VisualFallbackMaxColumns <= 0 || options.VisualFallbackMaxColumns > 256) {
            throw new ArgumentOutOfRangeException(
                nameof(options.VisualFallbackMaxColumns),
                "The XLS-compatible visual fallback must use between 1 and 256 columns.");
        }
        if (options.VisualFallbackMaxRows <= 0 || options.VisualFallbackMaxRows > 65536) {
            throw new ArgumentOutOfRangeException(
                nameof(options.VisualFallbackMaxRows),
                "The XLS-compatible visual fallback must use between 1 and 65,536 rows.");
        }
    }

    private static byte[] CreateExcelVisualFallbackBytes(
        ExcelVisualFallbackPlan plan,
        OfficeFormatDescriptor sourceFormat,
        OfficeFormatDescriptor destinationFormat,
        OfficeCompatibilityMode mode,
        ExcelDocumentConversionOptions options,
        string sourcePath,
        byte[]? sourceBytes) {
        using ExcelDocument fallback = ExcelDocument.Create();
        var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (ExcelVisualFallbackSheet sourceSheet in plan.Sheets) {
            string name = CreateFallbackSheetName(sourceSheet.Name, usedNames);
            ExcelSheet sheet = fallback.AddSheet(name);
            sheet.SetHidden(sourceSheet.Hidden);
            if (!OfficePngReader.TryDecode(sourceSheet.Image.Bytes, out OfficeRasterImage? raster)
                || raster == null) {
                throw new InvalidDataException($"The visual fallback could not decode rendered worksheet '{sourceSheet.Name}'.");
            }

            OfficeRasterImage sampled = ResizeForCellRaster(
                raster,
                options.VisualFallbackMaxColumns,
                options.VisualFallbackMaxRows);
            sheet.ApplyCompatibilityCellRaster(QuantizeToBiffPalette(sampled), sampled.Width, sampled.Height);
        }

        ExcelFileFormat target = string.Equals(destinationFormat.Extension, ".xls", StringComparison.Ordinal)
            ? ExcelFileFormat.Xls
            : ExcelFileFormat.Xlsb;
        byte[] bytes = fallback.ToBytes(
            target,
            new ExcelSaveOptions {
                LossPolicy = OfficeLossPolicy.Report,
                MaxOutputBytes = (options.SaveOptions ?? DefaultSaveOptions).MaxOutputBytes,
                XlsbUseSharedStrings = options.SaveOptions?.XlsbUseSharedStrings
            });
        if (!plan.EmbedSource) return bytes;
        if (sourceBytes == null) throw new InvalidOperationException("Embedded-source fallback requires source bytes.");
        return AttachExcelSourceCarrier(
            bytes,
            destinationFormat,
            sourceFormat.Id,
            Path.GetFileName(sourcePath),
            mode,
            sourceBytes);
    }

    private static byte[] AttachExcelSourceCarrier(
        byte[] destinationBytes,
        OfficeFormatDescriptor destinationFormat,
        string sourceFormatId,
        string sourceFileName,
        OfficeCompatibilityMode mode,
        byte[] sourceBytes) => destinationFormat.Encoding == OfficeFormatEncoding.CompoundBinary
        ? OfficeCompatibilitySourceCarrier.AttachToCompound(
            destinationBytes, sourceFormatId, sourceFileName, mode, sourceBytes)
        : OfficeCompatibilitySourceCarrier.AttachToPackage(
            destinationBytes, sourceFormatId, sourceFileName, mode, sourceBytes);

    private static OfficeRasterImage ResizeForCellRaster(
        OfficeRasterImage source,
        int maxColumns,
        int maxRows) {
        double scale = Math.Min(1D, Math.Min(
            maxColumns / (double)source.Width,
            maxRows / (double)source.Height));
        int width = Math.Max(1, (int)Math.Round(source.Width * scale));
        int height = Math.Max(1, (int)Math.Round(source.Height * scale));
        return OfficeRasterResampler.Resize(source, width, height, OfficeRasterResamplingMode.Bilinear);
    }

    private static IReadOnlyList<string> QuantizeToBiffPalette(OfficeRasterImage image) {
        string[] palette = BiffColorPalette.DefaultPaletteColors
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        OfficeColor[] colors = palette.Select(ParseArgb).ToArray();
        byte[] pixels = image.GetPixels();
        var result = new string[image.Width * image.Height];
        for (int index = 0; index < result.Length; index++) {
            int offset = index * 4;
            int alpha = pixels[offset + 3];
            int red = ((pixels[offset] * alpha) + (255 * (255 - alpha))) / 255;
            int green = ((pixels[offset + 1] * alpha) + (255 * (255 - alpha))) / 255;
            int blue = ((pixels[offset + 2] * alpha) + (255 * (255 - alpha))) / 255;
            int best = 0;
            int bestDistance = int.MaxValue;
            for (int paletteIndex = 0; paletteIndex < colors.Length; paletteIndex++) {
                int dr = red - colors[paletteIndex].R;
                int dg = green - colors[paletteIndex].G;
                int db = blue - colors[paletteIndex].B;
                int distance = (dr * dr * 3) + (dg * dg * 4) + (db * db * 2);
                if (distance >= bestDistance) continue;
                best = paletteIndex;
                bestDistance = distance;
                if (distance == 0) break;
            }
            result[index] = palette[best];
        }
        return result;
    }

    private static OfficeColor ParseArgb(string argb) => OfficeColor.FromRgb(
        System.Convert.ToByte(argb.Substring(2, 2), 16),
        System.Convert.ToByte(argb.Substring(4, 2), 16),
        System.Convert.ToByte(argb.Substring(6, 2), 16));

    private static string CreateFallbackSheetName(string source, HashSet<string> used) {
        char[] invalid = { ':', '\\', '/', '?', '*', '[', ']' };
        string sanitized = new string((source ?? string.Empty)
            .Select(character => invalid.Contains(character) ? '_' : character)
            .ToArray()).Trim('\'');
        if (string.IsNullOrWhiteSpace(sanitized)) sanitized = "Sheet";
        if (sanitized.Length > 31) sanitized = ExcelSheetNameText.Truncate(sanitized, 31);
        string candidate = sanitized;
        int suffix = 2;
        while (!used.Add(candidate)) {
            string ending = "_" + suffix++;
            candidate = ExcelSheetNameText.Truncate(sanitized, 31 - ending.Length) + ending;
        }
        return candidate;
    }

    private static void AddExcelSourceCarrierDiagnostic(
        List<OfficeConversionDiagnostic> diagnostics,
        bool embedded,
        bool hasMacros,
        bool visualFallback) {
        diagnostics.Add(new OfficeConversionDiagnostic(
            embedded ? "excel-source-carrier-embedded" : "excel-source-carrier-not-embedded",
            OfficeConversionDiagnosticCategory.DataLoss,
            OfficeConversionDiagnosticSeverity.Warning,
            embedded
                ? "The complete original source is retained in an inert, hash-verified OfficeIMO compatibility carrier. It is not executable or editable through the fallback workbook model."
                : "The original source carrier is not retained. Set EmbedSourceWhenLossy when deliberate byte-level recovery is required.",
            representsDataLoss: !embedded,
            embedded ? OfficeCompatibilityState.EmbeddedSource : OfficeCompatibilityState.Dropped,
            OfficeCompatibilityImpacts.Carrier | OfficeCompatibilityImpacts.Editability
                | (visualFallback ? OfficeCompatibilityImpacts.Semantic : OfficeCompatibilityImpacts.None)
                | (hasMacros
                    ? OfficeCompatibilityImpacts.Security | OfficeCompatibilityImpacts.Behavioral
                    : OfficeCompatibilityImpacts.None),
            fallbackArtifact: embedded ? OfficeCompatibilitySourceCarrier.PayloadPath : null));
    }
}
