namespace OfficeIMO.Visio;

/// <summary>Controls how a Visio drawing, template or stencil is saved.</summary>
/// <remarks>
/// A Visio file is written from the document model. Package parts the model does not cover, such as data recordsets and
/// validation rules, and a VBA project saved to a macro-free type cannot be kept. <see cref="OfficeOutputOptions.LossPolicy"/>
/// defaults to <see cref="OfficeLossPolicy.Fail"/>, which refuses such a save before the destination changes;
/// <see cref="OfficeLossPolicy.Report"/> writes the rest and lists what was dropped. Visio saves report no progress and format no
/// culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class VisioSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options that refuse loss.</summary>
    public VisioSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>
    /// Gets or sets the package type to write, or null for the type the destination's extension names. A stream, a byte array or
    /// another extension keeps the document's current <see cref="VisioDocument.PackageType"/>.
    /// </summary>
    public VisioPackageType? PackageType { get; set; }

    /// <summary>
    /// Gets or sets the file format written to a stream or returned by <see cref="VisioDocument.ToBytes"/>. A path's extension
    /// chooses the format itself: <c>.vdx</c>, <c>.vsx</c> and <c>.vtx</c> write Visio 2003 XML. Defaults to <see cref="VisioFileFormat.Vsdx"/>.
    /// </summary>
    /// <remarks>Visio 2003 XML carries macro-free drawings, stencils and templates; what it can't carry follows <see cref="OfficeOutputOptions.LossPolicy"/>.</remarks>
    public VisioFileFormat Format { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public VisioSaveOptions Clone() => (VisioSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (VisioSaveOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Visio");
        if (Progress != null) throw new ArgumentException("Visio saves report no progress, so Progress must stay null.", nameof(Progress));
        if (PackageType.HasValue && !Enum.IsDefined(typeof(VisioPackageType), PackageType.Value)) throw new ArgumentOutOfRangeException(nameof(PackageType));
        if (!Enum.IsDefined(typeof(VisioFileFormat), Format)) throw new ArgumentOutOfRangeException(nameof(Format));
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static VisioSaveOptions Snapshot(VisioSaveOptions? options) {
        VisioSaveOptions copy = options?.Clone() ?? new VisioSaveOptions();
        copy.Validate();
        return copy;
    }
}
