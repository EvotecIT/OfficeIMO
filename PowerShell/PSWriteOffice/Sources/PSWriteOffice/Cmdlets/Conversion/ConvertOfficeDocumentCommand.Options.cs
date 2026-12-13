using System.Management.Automation;
using OfficeIMO;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Conversion;

public sealed partial class ConvertOfficeDocumentCommand {
    // sourceNamesOnly: the inputs name in-memory sources (literal text, a live document, an OCR review), not paths.
    private OfficeConversionOptions CaptureOptions(IReadOnlyList<string> inputs, string target,
        IReadOnlyList<OfficeConversionCapability>? selectedRoutes = null, bool sourceNamesOnly = false) {
        target = target.ToLowerInvariant();
        var inputFormat = CaptureInputFormat();
        bool hasDirectory = !sourceNamesOnly && inputs.Any(Directory.Exists);
        // Each input's source extension is the same for every route, so it is resolved once.
        string[] inputExtensions = hasDirectory ? Array.Empty<string>()
            : inputs.Select(input => OfficeConversionCapabilityCatalog.GetSourceExtension(OfficeConverter.ConversionSourceName(input, inputFormat))).ToArray();
        var routes = selectedRoutes ?? OfficeWorkflowCommandUtilities.SupportedConversionRoutes.Where(route =>
            (Route == null || string.Equals(route.Id, Route, StringComparison.OrdinalIgnoreCase)) &&
            string.Equals(route.TargetExtension, target, StringComparison.OrdinalIgnoreCase) &&
            (hasDirectory ? Extension == null || route.SourceExtensions.Intersect(Extension.Select(NormalizeExtension), StringComparer.OrdinalIgnoreCase).Any()
                : inputExtensions.Any(extension => OfficeConverter.HasSourceExtension(route, extension))))
            .ToArray();
        // An explicitly empty batch selection belongs to the batch planner's AllowEmpty policy.
        bool emptyEpubOcrBatch = target == ".epub" && HasOcrRequest && selectedRoutes is { Count: 0 };
        if (!emptyEpubOcrBatch && !UsesOcr && Route != null && routes.Count == 0)
            throw new PSArgumentException("The selected route does not match the source and target extensions.");
        var engine = (EngineIntrinsics)SessionState.PSVariable.GetValue("ExecutionContext");
        if (target != ".epub" && (OcrLanguage != null || OcrPage != null))
            throw new PSArgumentException("OcrLanguage and OcrPage apply to PDF-to-EPUB conversion.");
        if (UsesOcr) CaptureOcrSettings(target);
        var result = UsesOcr ? OfficeConversionOptionBinding.CaptureOcr(engine, Options, target)
            : OfficeConversionOptionBinding.Capture(engine, Options, routes);
        if (Theme != null) OfficeConversionOptionBinding.ApplyTheme(result, Theme, routes);
        if (From != null) { result.SourceFormat = inputFormat.SourceFormat; result.SourceExtension = inputFormat.SourceExtension; }
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Password)))
            result.SourcePassword = Password.ToPlainText();
        if (MyInvocation.BoundParameters.ContainsKey(nameof(FailOnLoss))) result.LossPolicy = FailOnLoss ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(CompressPdf))) result.CompressPdfOutput = CompressPdf.IsPresent;
        result.WordLoad ??= new OfficeIMO.Word.WordLoadOptions { FailOnLoss = true };
        if (MyInvocation.BoundParameters.ContainsKey(nameof(AllowLegacyImportLoss))) result.WordLoad.FailOnLoss = !AllowLegacyImportLoss.IsPresent;
        if (Route != null) result.RouteId = Route;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(OutputProfile))) result.OutputProfile = OutputProfile;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(EpubReaderProfile))) (result.EpubSave ??= new()).ReaderProfile = EpubReaderProfile;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(EpubGrayscale))) (result.EpubSave ??= new()).GrayscaleImages = EpubGrayscale.IsPresent;
        result.FileConflict = FileConflict;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(MaximumInputBytes))) result.MaxInputBytes = MaximumInputBytes;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(MaximumOutputBytes))) result.MaxOutputBytes = MaximumOutputBytes;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(MaximumXmlCharactersInPart))) result.MaxXmlCharactersInPart = MaximumXmlCharactersInPart;
        if (target == ".epub" && HasOcrRequest) ApplyPdfEpubOcr(result, routes, emptyEpubOcrBatch);
        if (!emptyEpubOcrBatch) ApplyPageAndDpi(result, routes);
        return result;
    }

    private OfficeConversionOptions CaptureInputFormat() {
        object? value = Options is { Length: 1 } ? Options[0] : null;
        while (value is PSObject wrapped && !ReferenceEquals(value, wrapped.BaseObject)) value = wrapped.BaseObject;
        var result = value is OfficeConversionOptions options ? options.Clone() : new OfficeConversionOptions();
        if (OfficeFormatSelection.Parse(From) is { } from) {
            result.SourceFormat = from.Family;
            result.SourceExtension = from.PhysicalExtension;
        }
        return result;
    }

    private static string NormalizeExtension(string extension) => extension.StartsWith(".", StringComparison.Ordinal) ? extension : "." + extension;
}
