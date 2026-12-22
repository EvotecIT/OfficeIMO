using OfficeIMO.Workflows;
using OfficeIMO.Studio.Infrastructure.Localization;

namespace OfficeIMO.Studio.Features.Workflows;

public sealed record WorkflowProfileChoice(OfficeConversionProfile Value, string Label, string Description);

public sealed record WorkflowConflictChoice(OfficeFileConflictPolicy Value, string Label, string Description);

public sealed record HealthOperationChoice(OfficeWorkflowOperation Value, string Label, string Description, bool ProducesArtifact);

public sealed class ConversionRouteChoice {
    private readonly IStudioLocalizer? _localizer;

    public ConversionRouteChoice(OfficeWorkflowRoute route) : this(route, null) { }

    internal ConversionRouteChoice(OfficeWorkflowRoute route, IStudioLocalizer? localizer) {
        Route = route;
        _localizer = localizer;
    }

    public OfficeWorkflowRoute Route { get; }
    public string Label => Localize("Label", Route.Label);

    /// <summary>The format this conversion produces, by the name people know it by, such as "Word (.docx)".</summary>
    public string TargetLabel {
        get {
            string name = Route.TargetExtension.ToLowerInvariant() switch {
                ".docx" => "Word", ".xlsx" => "Excel", ".pptx" => "PowerPoint", ".azw3" => "Kindle",
                ".txt" => _localizer?.GetOrDefault("Conversion.Target.Text", "Plain text") ?? "Plain text",
                _ => Route.Target
            };
            return string.Equals("." + name, Route.TargetExtension, StringComparison.OrdinalIgnoreCase) ? name : $"{name} ({Route.TargetExtension})";
        }
    }
    public string Description => Localize("Description", Route.Description);
    public string Engine => Route.Engine;
    public string Fidelity => Localize("Fidelity", Shared("Conversion.Fidelity." + Route.Fidelity, Route.Fidelity)) + " · " +
        Localize("SupportLevel", Shared("Conversion.SupportLevel." + Route.SupportLevel, Route.SupportLevel));

    private string Shared(string key, string value) => _localizer?.GetOrDefault(key, Infrastructure.StudioMessages.Humanize(value)) ?? Infrastructure.StudioMessages.Humanize(value);
    public string KnownLimitations => Localize("KnownLimitations", Route.KnownLimitations);

    private string Localize(string property, string fallback) =>
        _localizer?.GetOrDefault($"Conversion.Route.{Route.Id}.{property}", fallback) ?? fallback;
}
