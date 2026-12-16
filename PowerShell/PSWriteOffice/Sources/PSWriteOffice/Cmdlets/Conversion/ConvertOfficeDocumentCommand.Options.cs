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
        var supported = new HashSet<string>(OfficeWorkflowCommandUtilities.SupportedConversionRoutes.Select(route => route.Id), StringComparer.OrdinalIgnoreCase);
        IEnumerable<OfficeConversionCapability> candidates = hasDirectory
                ? OfficeWorkflowCommandUtilities.SupportedConversionRoutes.Where(route =>
                    string.Equals(route.TargetExtension, target, StringComparison.OrdinalIgnoreCase) &&
                    (Extension == null || route.SourceExtensions.Intersect(Extension.Select(NormalizeExtension), StringComparer.OrdinalIgnoreCase).Any()))
                : inputs.SelectMany(input => OfficeConverter.FindRoutes(input, target, inputFormat)).Where(route => supported.Contains(route.Id))
                    .GroupBy(route => route.Id, StringComparer.OrdinalIgnoreCase).Select(group => group.First());
        IReadOnlyList<OfficeConversionCapability> routes = selectedRoutes ??
            candidates.Where(route => Route == null || string.Equals(route.Id, Route, StringComparison.OrdinalIgnoreCase)).ToArray();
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
        result.WordLoad ??= new OfficeIMO.Word.WordLoadOptions { LossPolicy = OfficeLossPolicy.Fail };
        if (MyInvocation.BoundParameters.ContainsKey(nameof(AllowLegacyImportLoss))) result.WordLoad.LossPolicy = AllowLegacyImportLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
        if (Route != null) result.RouteId = Route;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(OutputProfile))) result.OutputProfile = OutputProfile;
        result.FileConflict = FileConflict;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(MaxInputBytes))) result.MaxInputBytes = MaxInputBytes;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(MaxOutputBytes))) result.MaxOutputBytes = MaxOutputBytes;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(MaxXmlCharactersInPart))) result.MaxXmlCharactersInPart = MaxXmlCharactersInPart;
        if (target == ".epub" && HasOcrRequest) ApplyPdfEpubOcr(result, routes, emptyEpubOcrBatch);
        if (!emptyEpubOcrBatch) ApplyPageAndDpi(result, routes);
        return result;
    }

    private OfficeConversionOptions CaptureInputFormat() {
        OfficeConversionOptions result = CompleteOptions?.Clone() ?? new OfficeConversionOptions();
        if (OfficeFormatSelection.Parse(From) is { } from) {
            result.SourceFormat = from.Family;
            result.SourceExtension = from.PhysicalExtension;
        }
        return result;
    }

    private static string NormalizeExtension(string extension) => extension.StartsWith(".", StringComparison.Ordinal) ? extension : "." + extension;
}
