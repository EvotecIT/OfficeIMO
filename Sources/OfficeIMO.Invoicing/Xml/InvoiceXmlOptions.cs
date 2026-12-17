namespace OfficeIMO.Invoicing;

/// <summary>Explicit specification release, syntax and profile for deterministic invoice XML emission, plus the shared output settings.</summary>
/// <remarks>
/// <para>
/// For CII and UBL, <see cref="Release"/>, <see cref="Syntax"/> and <see cref="Profile"/> must name a combination the release defines;
/// <see cref="GetSupportedTargets"/> lists them. For <see cref="InvoiceSyntax.Fa3"/> the release and profile are not used and the
/// national declarations come from <see cref="Fa3"/>.
/// </para>
/// <para>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>, which refuses output when a lower Factur-X
/// profile cannot carry populated data. <see cref="OfficeLossPolicy.Report"/> allows only the documented, profile-defined reduction and lists
/// it as warnings in the report and in <see cref="InvoiceSerializer.InspectTarget"/>. Every other unsupported mapping is refused under
/// either policy. <see cref="OfficeOutputOptions.FileConflict"/> applies to path writes and <see cref="OfficeOutputOptions.MaxOutputBytes"/>
/// limits the encoded XML. Invoice values are written in their schemas' invariant form and writing reports no progress, so
/// <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </para>
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class InvoiceXmlOptions : OfficeOutputOptions {
    /// <summary>Creates options for EN 16931 1.3.16 CII output that refuse data loss.</summary>
    public InvoiceXmlOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>Specification and rules release. Defaults to <see cref="InvoiceSpecificationRelease.En16931_1_3_16"/>. Not used for FA(3).</summary>
    public InvoiceSpecificationRelease Release { get; set; } = InvoiceSpecificationRelease.En16931_1_3_16;
    /// <summary>Output syntax. Defaults to <see cref="InvoiceSyntax.Cii"/>.</summary>
    public InvoiceSyntax Syntax { get; set; } = InvoiceSyntax.Cii;
    /// <summary>Output guideline. Defaults to <see cref="InvoiceProfile.En16931"/>. Not used for FA(3).</summary>
    public InvoiceProfile Profile { get; set; } = InvoiceProfile.En16931;
    /// <summary>National declarations used when <see cref="Syntax"/> is <see cref="InvoiceSyntax.Fa3"/>.</summary>
    public Fa3InvoiceDeclarations Fa3 { get; set; } = new Fa3InvoiceDeclarations();

    /// <summary>Returns every CII and UBL target a release defines, each refusing data loss.</summary>
    public static IReadOnlyList<InvoiceXmlOptions> GetSupportedTargets() {
        var targets = new List<InvoiceXmlOptions>();
#if NET5_0_OR_GREATER
        var releases = Enum.GetValues<InvoiceSpecificationRelease>();
        var profiles = Enum.GetValues<InvoiceProfile>();
#else
        var releases = (InvoiceSpecificationRelease[])Enum.GetValues(typeof(InvoiceSpecificationRelease));
        var profiles = (InvoiceProfile[])Enum.GetValues(typeof(InvoiceProfile));
#endif
        foreach (InvoiceSpecificationRelease release in releases)
            foreach (InvoiceSyntax syntax in new[] { InvoiceSyntax.Cii, InvoiceSyntax.Ubl })
                foreach (InvoiceProfile profile in profiles)
                    if (InvoiceSpecificationContracts.IsSupported(release, syntax, profile))
                        targets.Add(new InvoiceXmlOptions { Release = release, Syntax = syntax, Profile = profile });
        return targets.AsReadOnly();
    }

    /// <summary>Creates an independent copy.</summary>
    public InvoiceXmlOptions Clone() => (InvoiceXmlOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (InvoiceXmlOptions)MemberwiseClone();
        copy.Fa3 = Fa3?.Clone()!;
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (!Enum.IsDefined(typeof(InvoiceSyntax), Syntax)) throw new ArgumentOutOfRangeException(nameof(Syntax));
        if (Syntax == InvoiceSyntax.Fa3) {
            if (Fa3 is null) throw new ArgumentException("FA(3) output needs its national declarations.", nameof(Fa3));
            Fa3.Validate();
        } else {
            InvoiceSpecificationContracts.Validate(Release, Syntax, Profile);
        }
        RejectCulture("Invoice XML");
        if (Progress != null) throw new ArgumentException("Invoice XML writing reports no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy one call works on.</summary>
    internal static InvoiceXmlOptions Snapshot(InvoiceXmlOptions options) {
        ArgumentNullException.ThrowIfNull(options);
        InvoiceXmlOptions copy = options.Clone();
        copy.Validate();
        return copy;
    }

    /// <summary>The format name reports use.</summary>
    internal string FormatName => Syntax switch { InvoiceSyntax.Ubl => "UBL", InvoiceSyntax.Fa3 => "KSeF FA(3)", _ => "CII" };
}
