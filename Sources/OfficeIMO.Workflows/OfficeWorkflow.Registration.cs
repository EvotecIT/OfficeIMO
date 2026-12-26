using OfficeIMO.Core.Internal;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    private static readonly Lazy<bool> ConverterRegistration = new(RegisterBuiltinConversions);

    private static bool RegisterBuiltinConversions() {
        foreach (OfficeWorkflowRoute route in OfficeWorkflowCatalog.ExecutableRoutes.Where(route => !OfficeConverter.IsBuiltinRoute(route.Id) && !IsPairRoute(route.Id) && !IWork.IWorkWorkflow.IsRoute(route.Id)))
            OfficeConverter.Register(new BuiltinWorkflowRoute(route.Id));
        foreach (string id in PairRouteIds) OfficeConverter.Register(new PairRoute(id));
        foreach (IOfficeConversionRoute route in ImportedEbookRoutes) OfficeConverter.Register(route);
        foreach (IOfficeConversionRoute route in ReportRoutes) OfficeConverter.Register(route);
        IWork.IWorkWorkflow.RegisterConversions();
        return true;
    }

    // Pair adapters are owned by OfficeConverter registrations; the runner delegates to them instead of re-registering itself.
    internal static bool IsPairRoute(string id) => PairRouteIds.Contains(id, StringComparer.OrdinalIgnoreCase) || IsImportedEbookRoute(id);

    internal static bool IsImportedEbookRoute(string id) =>
        ImportedEbookRoutes.Any(route => route.Id.Equals(id, StringComparison.OrdinalIgnoreCase));

    /// <summary>Registers the additional Workflows conversion engines with <see cref="OfficeConverter"/>. Repeated calls reuse the same registrations.</summary>
    public static void RegisterConversions() => _ = ConverterRegistration.Value;

    internal static IOfficeConversionRoute CreateConversionRoute(OfficeWorkflowConversionRegistration registration) =>
        registration.DirectoryPackageInput == null ? new WorkflowRoute(registration.RouteId, registration)
            : new DirectoryWorkflowRoute(registration);

    private sealed class BuiltinWorkflowRoute(string id) : WorkflowRoute(id), IOfficeConversionCheckpointOwner {
        public string CaptureConfiguration(OfficeConversionOptions options) =>
            "LossPolicy=" + options.LossPolicy + "\n" + OfficeWorkflowCheckpointSettings.Capture(options, Id);

    }

    private sealed class DirectoryWorkflowRoute(OfficeWorkflowConversionRegistration registration)
        : WorkflowRoute(registration.RouteId, registration), IOfficeConversionDirectoryOwner {
        public OfficeConversionExecutionInput CaptureDirectoryInput(string path, OfficeConversionOptions options, OfficeOperationLimits limits) {
            OfficeWorkflowStreamInput input = Registration!.DirectoryPackageInput!(path, limits,
                Registration.SnapshotSettings(options.RouteOptions));
            return new OfficeConversionExecutionInput(input.Name, input.OpenRead, input.ExpectedSha256, input.SourcePublicationGuard);
        }
    }
}
