using System.Management.Automation;
using OfficeIMO;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Conversion;

public sealed partial class ConvertOfficeDocumentCommand {
    /// <summary>Caller-owned live document. Conversion captures current edits without saving or closing its source. Piped FileInfo objects and path strings convert as files.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Document")]
    [ValidateNotNull]
    public object Document { get; set; } = null!;

    // The document that OutputPath already belongs to.
    private string? _liveInput;

    private async Task ConvertLiveDocumentAsync() {
        if (NoClobber && AutoRename) throw new PSArgumentException("NoClobber and AutoRename cannot be combined.");
        if (SkipUpToDate) throw new PSArgumentException("SkipUpToDate applies to file inputs, not live documents.");
        if (OfficeArgumentValue.Unwrap(Document) is OfficeIMO.Pdf.Ocr.PdfSearchableOcrReview review) { await ConvertOcrReviewAsync(review); return; }
        if (HasOcrRequest) throw new PSArgumentException("OCR requires an original image/PDF path or an existing OCR review.");
        var source = OfficeLiveDocumentSource.Create(Document);
        var target = OfficeFormatSelection.Parse(To ?? System.IO.Path.GetExtension(OutputPath))!.For(new[] { source.Name }, OutputPath);
        bool outputText = AsString.IsPresent || OutputPath == null;
        if (outputText && !IsTextExtension(target.Extension)) throw new PSArgumentException("A binary target requires OutputPath.");
        if (AsString && OutputPath != null) throw new PSArgumentException("AsString and OutputPath cannot be combined.");
        if (OfficeFormatSelection.Parse(From) is { } from && !from.Matches(source.Extension))
            throw new PSArgumentException("From must match the live document's native format.");
        string? outputPath = OutputPath == null ? null : OfficePath.ResolveOutput(SessionState, OutputPath, directory: false);
        if (outputPath != null && !target.Matches(System.IO.Path.GetExtension(outputPath)))
            throw new PSArgumentException("To and the OutputPath extension must name the same target format.");
        if (outputPath != null && source.Path != null && OfficePath.AreEquivalent(source.Path, outputPath))
            throw new PSArgumentException("The conversion destination must differ from the live document's associated source.");
        var options = CaptureOptions(new[] { source.Name }, target.Extension, sourceNamesOnly: true);
        options.SourceName = source.Name;
        options.TargetName = outputPath == null ? "output" + target.Extension : System.IO.Path.GetFileName(outputPath);
        if (source.Path != null) options.ResourceDirectory = System.IO.Path.GetDirectoryName(source.Path);
        if (outputPath != null && !AutoRename) {
            if (_liveInput != null) throw new PSArgumentException(OfficeOutputNameClaims.Conflict(_liveInput, source.Name, outputPath,
                "Use AutoRename to number them, or give each document its own OutputPath."));
            _liveInput = source.Name;
        }
        if (!ShouldProcess(outputPath ?? "in-memory " + target.Extension + " output", "Convert live document")) return;
        byte[] bytes = source.Capture(CancelToken);
        if (bytes.LongLength > options.MaxInputBytes)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Office, nameof(MaxInputBytes), options.MaxInputBytes, bytes.LongLength, "The live document exceeds MaxInputBytes.");
        using var input = new MemoryStream(bytes, writable: false);
        OfficeConversionReport report;
        if (outputText) {
            using var output = new MemoryStream();
            report = await OfficeConverter.ConvertAsync(input, OfficeConverter.GetFormat(source.Extension), output,
                OfficeConverter.GetFormat(target.Extension), options, CancelToken);
            SetSummary(report);
            WriteObject(TextEncoding.GetString(output.ToArray()));
        } else {
            report = await ConvertFileOutputAsync(outputPath!, () => OfficeConverter.ConvertAsync(input, OfficeConverter.GetFormat(source.Extension), outputPath!, options, CancelToken));
            SetSummary(report);
            WriteObject(report);
            OpenPublishedOutput(report);
        }
    }
}
