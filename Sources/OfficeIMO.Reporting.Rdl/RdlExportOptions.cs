namespace OfficeIMO.Reporting.Rdl;

/// <summary>Controls saving a report as RDL.</summary>
[PowerForge.Fluent.Fluent]
public sealed class RdlExportOptions : OfficeOutputOptions {
    /// <summary>
    /// Writes a ZIP package with Report.rdl, the child reports and a Manifest.xml that maps their datasets and link parameters.
    /// Use it for reports with subreports. The default writes one .rdl file.
    /// </summary>
    public bool Package { get; set; }

    /// <summary>Creates an independent copy of these settings.</summary>
    public RdlExportOptions Clone() => (RdlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new RdlExportOptions { Package = Package };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("RDL");
    }

    internal static RdlExportOptions CreateEffective(RdlExportOptions? options) {
        var effective = options?.Clone() ?? new RdlExportOptions();
        effective.Validate();
        return effective;
    }
}
