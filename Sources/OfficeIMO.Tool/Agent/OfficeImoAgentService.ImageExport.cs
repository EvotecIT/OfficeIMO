using OfficeIMO.Core.Internal;
using OfficeIMO.Email;
using OfficeIMO.Epub;
using OfficeIMO.Epub.Image;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odt.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Visio;
using OfficeIMO.Word;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    /// <summary>Source extensions whose pages, slides or worksheets the image export renders.</summary>
    internal static IReadOnlyList<string> ImageExportExtensions { get; } = [
        ".docx", ".docm", ".dotx", ".dotm", ".xlsx", ".xlsm", ".xltx", ".xltm", ".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm",
        ".pdf", ".vsdx", ".odt", ".ods", ".odp", ".rtf", ".eml", ".epub"
    ];

    /// <summary>Renders pages, slides or worksheets through the owning engine's image export into a new folder.</summary>
    internal async Task<AgentPdfWorkflowResult> ExportImagesAsync(string path, string outputDirectory, string format = "png",
        string? pages = null, double scale = 1, long maxInputBytes = 268435456, long maxOutputBytes = 536870912,
        int maxOutputCharacters = 4000, CancellationToken cancellationToken = default) {
        maxOutputCharacters = ValidateOutputBudget(maxOutputCharacters);
        OfficeImageExportFormat imageFormat = format.ToLowerInvariant() switch {
            "png" => OfficeImageExportFormat.Png, "jpeg" or "jpg" => OfficeImageExportFormat.Jpeg,
            "webp" => OfficeImageExportFormat.Webp, "tiff" or "tif" => OfficeImageExportFormat.Tiff,
            "svg" => OfficeImageExportFormat.Svg,
            _ => throw new AgentUsageException("Image format must be png, jpeg, webp, tiff, or svg.")
        };
        if (scale is <= 0 or > 8 || double.IsNaN(scale)) throw new AgentUsageException("Scale must be greater than 0 and at most 8.");
        if (maxOutputBytes is < 1 or > PdfWorkflowSettings.MaximumBytes) throw new AgentUsageException("maxOutputBytes must be from 1 through 2147483591.");
        OfficePageSelector? selector;
        try { selector = pages is null ? null : OfficePageSelector.Parse(pages); }
        catch (Exception exception) when (exception is ArgumentException or FormatException) {
            throw new AgentUsageException("The page selection is not valid: " + AgentJson.Limit(exception.Message, 200), exception);
        }

        (string input, string extension) = ResolveImageSource(path, maxInputBytes);
        string destination = PreparePdfOutput(outputDirectory, [input], true, false, "export-images", maxOutputCharacters);

        T Configure<T>(T options) where T : OfficeImageExportOptions {
            options.Format = imageFormat;
            options.PageSelector = selector;
            options.Scale = scale;
            options.MaxOutputBytes = maxOutputBytes;
            options.FileConflict = OfficeFileConflictPolicy.Fail;
            return options;
        }

        string staging = OfficeTemporaryDirectory.Create(".image-export-", Path.GetDirectoryName(destination)!);
        string identity = OfficeImoToolPathSafety.GetPhysicalIdentityKey(staging);
        try {
            // The private staging folder keeps owner-only access; the published folder gets the usual permissions.
            string folder = Path.Combine(staging, "images");
            Directory.CreateDirectory(folder);
            OfficeConversionReport report = await Task.Run(() => {
                using Stream source = _pathPolicy.OpenInput(input, maxInputBytes);
                return extension switch {
                    ".docx" or ".docm" or ".dotx" or ".dotm" => Save(WordDocument.Load(source, new WordLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly }, cancellationToken),
                        document => document.SaveAsImages(folder, Configure(new WordImageExportOptions()), cancellationToken)),
                    ".xlsx" or ".xlsm" or ".xltx" or ".xltm" => Save(ExcelDocument.Load(source, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly }, cancellationToken),
                        document => document.SaveAsImages(folder, Configure(new ExcelImageExportOptions()), cancellationToken)),
                    ".pptx" or ".pptm" or ".potx" or ".potm" or ".ppsx" or ".ppsm" => Save(PowerPointDocument.Load(source, new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly }, cancellationToken),
                        document => document.SaveAsImages(folder, Configure(new PowerPointImageExportOptions()), cancellationToken)),
                    ".pdf" => Save(PdfDocument.Load(source, new PdfLoadOptions { MaxInputBytes = maxInputBytes }, cancellationToken),
                        document => document.SaveAsImages(folder, Configure(new PdfImageExportOptions()), cancellationToken)),
                    ".vsdx" => Save(VisioDocument.Load(source, new VisioLoadOptions { MaxInputBytes = maxInputBytes }, cancellationToken),
                        document => document.SaveAsImages(folder, Configure(new VisioImageExportOptions()), cancellationToken)),
                    ".odt" => Save(OdtDocument.Load(source, cancellationToken: cancellationToken),
                        document => document.SaveAsImages(folder, Configure(new OdtImageExportOptions()), cancellationToken)),
                    ".ods" => Save(OdsDocument.Load(source, cancellationToken: cancellationToken),
                        document => document.SaveAsImages(folder, Configure(new OdsImageExportOptions()), cancellationToken)),
                    ".odp" => Save(OdpDocument.Load(source, cancellationToken: cancellationToken),
                        document => document.SaveAsImages(folder, Configure(new OdpImageExportOptions()), cancellationToken)),
                    ".rtf" => Save(RtfDocument.Load(source, new RtfLoadOptions { MaxInputBytes = maxInputBytes }, cancellationToken),
                        document => document.SaveAsImages(folder, Configure(new RtfImageExportOptions()), cancellationToken)),
                    ".eml" => Save(EmailDocument.Load(source, new EmailLoadOptions { MaxInputBytes = maxInputBytes }, cancellationToken),
                        document => document.SaveAsImages(folder, Configure(new EmailImageExportOptions()), cancellationToken)),
                    _ => EpubDocument.Load(source, new EpubLoadOptions { MaxInputBytes = maxInputBytes }, cancellationToken)
                        .SaveAsImages(folder, Configure(new EpubImageExportOptions()), cancellationToken)
                };
            }, cancellationToken).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            if (OfficeImoToolPathSafety.GetPhysicalIdentityKey(staging) != identity
                || !string.Equals(destination, _pathPolicy.ResolveOutput(outputDirectory), StringComparison.Ordinal))
                throw new UnauthorizedAccessException("The image output folder changed during the export.");
            OfficeFileCommit.CommitTemporaryDirectory(folder, destination);
            AgentPdfArtifact[] artifacts = report.OutputFiles
                .Select(file => Path.Combine(destination, Path.GetRelativePath(folder, file)))
                .Select(file => new AgentPdfArtifact { Path = file, SizeBytes = new FileInfo(file).Length }).ToArray();
            return PdfResult("export-images", OfficeWorkflowStatus.Completed, OfficeWorkflowFailureKind.None, destination,
                artifacts.Sum(static artifact => artifact.SizeBytes), artifacts, report.Diagnostics, maxOutputCharacters);
        } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException or OfficeLimitExceededException
            || OfficeInputFailure.Is(exception)) {
            throw new AgentUsageException("The images could not be exported: " + AgentJson.Limit(exception.Message, 240), exception);
        } finally {
            if (Directory.Exists(staging) && OfficeImoToolPathSafety.GetPhysicalIdentityKey(staging) == identity)
                Directory.Delete(staging, recursive: true);
        }
    }

    private (string Input, string Extension) ResolveImageSource(string path, long maxInputBytes) {
        if (maxInputBytes is < 1 or > PdfWorkflowSettings.MaximumBytes) throw new AgentUsageException("maxInputBytes must be from 1 through 2147483591.");
        string input = _pathPolicy.ResolveInput(path);
        string extension = Path.GetExtension(input).ToLowerInvariant();
        if (!File.Exists(input) || !ImageExportExtensions.Contains(extension))
            throw new AgentUsageException("Select one local " + string.Join(", ", ImageExportExtensions) + " file.");
        if (new FileInfo(input).Length > maxInputBytes) throw new AgentUsageException("The input exceeds maxInputBytes.");
        return (input, extension);
    }

    private static OfficeConversionReport Save<TDocument>(TDocument document, Func<TDocument, OfficeConversionReport> save)
        where TDocument : IDisposable {
        using (document) return save(document);
    }
}
