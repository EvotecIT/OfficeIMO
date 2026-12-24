using OfficeIMO.Epub;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Ocr;
using OfficeIMO.Tool.Commands.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Workflows;
using System.Text;

namespace OfficeIMO.Tool.Commands.Convert;

internal static class RouteConvertCommand {
    // Rendered from the catalog so help never drifts from what the command accepts.
    internal static string RouteList() {
        var builder = new StringBuilder("Routes:").Append(Environment.NewLine);
        foreach (var route in ConvertRoutes.All()) {
            builder.Append("  ").Append((route.Source + " -> " + route.Target).PadRight(28))
                .Append(string.Join(" ", route.SourceExtensions)).Append(" -> ").Append(route.TargetExtension)
                .Append(Environment.NewLine);
        }
        return builder.ToString();
    }

    internal static async Task<int> RunAsync(
        string[] args,
        Stream standardOutput,
        TextWriter standardError,
        CancellationToken cancellationToken = default) {
        try {
            RouteConvertArguments parsed = RouteConvertArguments.Parse(args);
            if (parsed.Help) {
                await WriteUtf8Async(standardOutput, ConvertCommand.Usage + Environment.NewLine + RouteList(), cancellationToken).ConfigureAwait(false);
                return (int)OfficeImoToolExitCode.Success;
            }

            cancellationToken.ThrowIfCancellationRequested();
            string inputPath = Path.GetFullPath(parsed.InputPath!);
            string outputPath = Path.GetFullPath(parsed.OutputPath!);
            if (!File.Exists(inputPath)) throw new FileNotFoundException("Input document was not found.", inputPath);
            if (!parsed.Force && File.Exists(outputPath)) throw new RouteConvertOutputExistsException(outputPath);

            OfficeIMO.Workflows.OfficeWorkflow.RegisterConversions();
            OfficeConversionReport report = await OfficeConverter.ConvertAsync(inputPath, outputPath,
                CreateOptions(parsed), cancellationToken).ConfigureAwait(false);
            await WriteDiagnosticsAsync(report, standardError).ConfigureAwait(false);
            await WriteUtf8Async(standardOutput, report.OutputPath + Environment.NewLine, CancellationToken.None).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        } catch (ArgumentException exception) when (exception.ParamName == nameof(OfficeOutputOptions.Culture)) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Usage;
        } catch (RouteConvertUsageException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            await standardError.WriteLineAsync(ConvertCommand.Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Usage;
        } catch (OperationCanceledException) {
            await standardError.WriteLineAsync("Conversion cancelled.").ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Cancelled;
        } catch (FileNotFoundException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.InputNotFound;
        } catch (RouteConvertOutputExistsException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OutputFailed;
        } catch (Exception exception) when (OfficeIMO.Core.Internal.OfficeOutputLimit.Is(exception)) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OutputFailed;
        } catch (OfficeConversionException exception) {
            if (exception.Report is OfficeConversionReport report) await WriteDiagnosticsAsync(report, standardError).ConfigureAwait(false);
            IReadOnlyList<OfficeDiagnostic> findings = (exception.Report as OfficeConversionReport)?.Diagnostics ?? [];
            if (!findings.Any(finding => finding.Message == exception.Message))
                await standardError.WriteLineAsync(OfficeIMO.Workflows.WorkflowFailureText.Plain(exception.Message)).ConfigureAwait(false);
            if (findings.Any(finding => finding.Code == OfficeDiagnosticCodes.ConversionInputUnsupported)) return (int)OfficeImoToolExitCode.UnsupportedInput;
            if (findings.Any(finding => finding.Code == OfficeDiagnosticCodes.ConversionInputNotFound)) return (int)OfficeImoToolExitCode.InputNotFound;
            if (findings.Any(finding => finding.Code == OfficeDiagnosticCodes.ConversionRequestInvalid)) return (int)OfficeImoToolExitCode.Usage;
            if (findings.Any(finding => finding.Code == OfficeDiagnosticCodes.ConversionOutputFailed)) return (int)OfficeImoToolExitCode.OutputFailed;
            return (int)OfficeImoToolExitCode.OperationFailed;
        } catch (Exception exception) when (exception is InvalidDataException || OfficeIMO.Core.Internal.OfficeInputFailure.Is(exception)
            || exception is OfficeLimitExceededException && !OfficeIMO.Core.Internal.OfficeContentLimit.Is(exception)) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        } catch (IOException exception) when (!OfficeIMO.Core.Internal.OfficeContentLimit.Is(exception)) {
            await standardError.WriteLineAsync("I/O failed: " + exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        } catch (UnauthorizedAccessException exception) {
            await standardError.WriteLineAsync("Access failed: " + exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OutputFailed;
        } catch (Exception exception) {
            await standardError.WriteLineAsync("Conversion failed: " + (OfficeIMO.Workflows.WorkflowFailureText.Permission(exception) ?? exception.GetType().Name + ": " + exception.Message)).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OperationFailed;
        }
    }

    private static OfficeConversionOptions CreateOptions(RouteConvertArguments arguments) {
        OfficePackageSecurityOptions packageSecurity = OfficePackageSecurityOptions.SecureDefaults;
        packageSecurity.MaxPackageBytes = arguments.MaxInputBytes;
        packageSecurity.MaxXmlCharactersInPart = arguments.MaxCharactersInPart;
        var openSettings = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = arguments.MaxCharactersInPart };
        return new OfficeConversionOptions {
            RouteId = arguments.RouteId,
            Culture = arguments.Culture,
            EpubSave = arguments.EpubProfile.HasValue || arguments.EpubGrayscale
                ? new EpubSaveOptions { ReaderProfile = arguments.EpubProfile ?? EpubReaderProfile.Standard, GrayscaleImages = arguments.EpubGrayscale } : null,
            OutputProfile = arguments.TextOnly ? OfficeConversionProfile.TextOnly : OfficeConversionProfile.Faithful,
            FileConflict = arguments.Force ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail,
            LossPolicy = arguments.FailOnLoss ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report,
            MaxInputBytes = arguments.MaxInputBytes,
            MaxOutputBytes = arguments.MaxOutputBytes,
            MaxXmlCharactersInPart = arguments.MaxCharactersInPart,
            WordLoad = new WordLoadOptions {
                AccessMode = OfficeDocumentAccessMode.ReadOnly, MaxInputBytes = arguments.MaxInputBytes,
                PackageSecurity = packageSecurity, PackageOptions = openSettings,
                LossPolicy = Path.GetExtension(arguments.InputPath!).Equals(".doc", StringComparison.OrdinalIgnoreCase) && !arguments.AllowLegacyLoss
                    ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report
            },
            ExcelLoad = new ExcelLoadOptions {
                AccessMode = OfficeDocumentAccessMode.ReadOnly, MaxInputBytes = arguments.MaxInputBytes,
                PackageSecurity = packageSecurity, PackageOptions = openSettings
            },
            PowerPointLoad = new PowerPointLoadOptions {
                AccessMode = OfficeDocumentAccessMode.ReadOnly, MaxInputBytes = arguments.MaxInputBytes,
                PackageSecurity = packageSecurity, PackageOptions = openSettings
            },
            Data = arguments.IsDataRoute ? CreateDataOptions(arguments) : null,
            PlainTextPdf = new PdfTextImportOptions { EncodingName = arguments.TextEncoding, TabSize = arguments.TabSize },
            RouteOptions = new OfficeWorkflowRouteOptions {
                ProjectFormat = arguments.ProjectFormat,
                ProjectCurrencyCode = arguments.ProjectCurrencyCode,
                PdfEpub = CreatePdfEpubOptions(arguments),
                DjVu = arguments.IsDjVuInput ? new OfficeIMO.DjVu.Pdf.DjVuPdfExportOptions() : null,
                Draw = arguments.IsDrawInput ? arguments.Diagram : null
            }
        };
    }

    private static PdfEpubOptions? CreatePdfEpubOptions(RouteConvertArguments arguments) {
        if (!arguments.UseEpubOcr)
            return arguments.EpubLayout is { } layout ? new PdfEpubOptions { Layout = layout } : null;

        var catalog = new OcrEngineCatalog();
        try {
            PdfOcrProviderLoader.LoadExplicitAssemblies(catalog, arguments.OcrProviderAssemblies);
            return PdfEpubOcr.CreateOptions(catalog, null, arguments.EpubLayout, arguments.OcrLanguage, arguments.OcrPages);
        } catch (KeyNotFoundException) {
            throw new RouteConvertUsageException("PDF EPUB OCR requires the optional OfficeIMO.Ocr.Tesseract provider. Pass its path with --ocr-provider-assembly.");
        } catch (Exception error) when (error is FileNotFoundException or ArgumentException or PlatformNotSupportedException) {
            throw new RouteConvertUsageException(error.Message);
        }
    }

    private static OfficeIMO.Data.Conversions.DataConversionOptions CreateDataOptions(RouteConvertArguments arguments) {
        var options = new OfficeIMO.Data.Conversions.DataConversionOptions {
            Select = arguments.Select, Columns = arguments.Columns, Sheet = arguments.Sheet, Range = arguments.Range
        };
        if (arguments.RootName != null) options.RootName = arguments.RootName;
        return options;
    }

    private static async Task WriteDiagnosticsAsync(OfficeConversionReport report, TextWriter error) {
        foreach (OfficeDiagnostic diagnostic in report.Diagnostics) {
            string context = diagnostic.Format is null ? string.Empty : " [" + diagnostic.Format + "]";
            if (diagnostic.Location is not null) context += " [" + diagnostic.Location + "]";
            await error.WriteLineAsync(diagnostic.Severity + " " + diagnostic.Code + context + ": " + OfficeIMO.Workflows.WorkflowFailureText.Plain(diagnostic.Message)).ConfigureAwait(false);
        }
    }

    private static async Task WriteUtf8Async(Stream output, string value, CancellationToken cancellationToken) {
        byte[] bytes = Encoding.UTF8.GetBytes(value);
        await output.WriteAsync(bytes.AsMemory(), cancellationToken).ConfigureAwait(false);
    }
}

internal sealed class RouteConvertOutputExistsException : IOException {
    internal RouteConvertOutputExistsException(string outputPath)
        : base("Output already exists. Use --force to replace it: " + outputPath) { }
}
