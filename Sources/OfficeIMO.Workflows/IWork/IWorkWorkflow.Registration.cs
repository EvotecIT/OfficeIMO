namespace OfficeIMO.Workflows.IWork;

public static partial class IWorkWorkflow {
    private static readonly Lazy<bool> ConverterRegistration = new(() => {
        foreach (OfficeWorkflowConversionRegistration registration in DefaultRegistrations)
            OfficeConverter.Register(OfficeWorkflow.CreateConversionRoute(registration));
        return true;
    });

    private static readonly Lazy<IReadOnlyList<OfficeWorkflowConversionRegistration>> Defaults = new(() => CreateRegistrations());

    /// <summary>The conversions that every runner with built-in routes executes.</summary>
    internal static IReadOnlyList<OfficeWorkflowConversionRegistration> DefaultRegistrations => Defaults.Value;

    internal static bool IsRoute(string id) => id.ToLowerInvariant() is
        "pages-docx" or "pages-pdf" or "numbers-xlsx" or "numbers-pdf" or "keynote-pptx" or "keynote-pdf";

    /// <summary>Registers only the bounded Pages, Numbers and Keynote conversions with <see cref="OfficeConverter"/>. <see cref="OfficeWorkflow.RegisterConversions"/> includes them. Repeated calls reuse the same registrations. Per-operation options use <see cref="IWorkWorkflowOptions"/>.</summary>
    public static void RegisterConversions() => _ = ConverterRegistration.Value;
}
