namespace OfficeIMO.Invoicing;

/// <summary>Parsed editable invoice together with source identity and all unmapped business data.</summary>
public sealed class InvoiceReadResult {
    private readonly byte[] _source;
    internal InvoiceReadResult(Invoice invoice, InvoiceProfileDeclaration declaration, byte[] source, IReadOnlyList<InvoiceDiagnostic> unmapped,
        Fa3InvoiceDetails? fa3 = null) {
        Invoice = invoice; Declaration = declaration; _source = source; UnmappedData = unmapped; Fa3 = fa3;
    }
    /// <summary>Editable semantic model. Declared source amounts remain available for comparison. For FA(3) this is a partial common projection.</summary>
    public Invoice Invoice { get; }
    /// <summary>Source syntax and guideline declaration.</summary>
    public InvoiceProfileDeclaration Declaration { get; }
    /// <summary>National FA(3) data when <see cref="InvoiceProfileDeclaration.Syntax"/> is <see cref="InvoiceSyntax.Fa3"/>; otherwise null.</summary>
    public Fa3InvoiceDetails? Fa3 { get; }
    /// <summary>Elements, attributes or semantic variations that the model could not preserve.</summary>
    public IReadOnlyList<InvoiceDiagnostic> UnmappedData { get; }
    /// <summary>
    /// True when the supported model can represent all observed source business data. For FA(3) this also requires
    /// <see cref="Fa3InvoiceDetails.CommonMappingDiagnostics"/> to hold no errors.
    /// </summary>
    /// <remarks>Check this before writing an edited model with <see cref="InvoiceSerializer"/>: a rewrite carries only what the model holds.</remarks>
    public bool HasCompleteMapping => UnmappedData.Count == 0 &&
        (Fa3 == null || Fa3.CommonMappingDiagnostics.All(item => item.Severity != OfficeDiagnosticSeverity.Error));
    /// <summary>Returns the original bytes unchanged, regardless of subsequent model edits.</summary>
    public byte[] GetOriginalBytes() => (byte[])_source.Clone();
}

/// <summary>Bounded syntax conversion result. Failure returns diagnostics and no output bytes.</summary>
public sealed class InvoiceConversionResult {
    private readonly byte[]? _xml;
    internal InvoiceConversionResult(byte[]? xml, IReadOnlyList<InvoiceDiagnostic> diagnostics) { _xml = xml; Diagnostics = diagnostics; }
    /// <summary>True when conversion produced XML without discarding observed business data.</summary>
    public bool Succeeded => _xml != null;
    /// <summary>Converted XML as a defensive copy, or null when conversion is blocked.</summary>
    public byte[]? Xml => _xml == null ? null : (byte[])_xml.Clone();
    /// <summary>Unmapped fields, unsupported target fields, model errors and profile changes.</summary>
    public IReadOnlyList<InvoiceDiagnostic> Diagnostics { get; }
}

/// <summary>Native CII/UBL/FA(3) conversion over the same model used for authoring and presentation.</summary>
public static class InvoiceConverter {
    /// <summary>
    /// Converts only when the source mapping, model and target contract are complete; bounded diagnostics retain the highest omitted severity.
    /// An FA(3) source converts only when its national semantics map to the common model without loss.
    /// </summary>
    /// <param name="bytes">Source CII, UBL or FA(3) XML; a byte array converts implicitly.</param>
    /// <param name="target">Output contract.</param>
    /// <param name="options">Input limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the conversion.</param>
    public static InvoiceConversionResult Convert(ReadOnlyMemory<byte> bytes, InvoiceXmlOptions target, InvoiceLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(target);
        InvoiceXmlOptions settings = InvoiceXmlOptions.Snapshot(target);
        InvoiceReadResult source;
        try { source = InvoiceParser.Read(bytes, options, cancellationToken); }
        catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException or System.Xml.XmlException) {
            return new InvoiceConversionResult(null, new[] { new InvoiceDiagnostic("INV-CONVERSION-INPUT", exception.Message, "Source") });
        }
        var diagnostics = new InvoiceDiagnosticBuffer();
        diagnostics.AddRange(source.UnmappedData);
        if (source.Fa3 != null) diagnostics.AddRange(source.Fa3.CommonMappingDiagnostics);
        diagnostics.AddRange(InvoiceSerializer.InspectTarget(source.Invoice, settings));
        if (settings.Syntax != InvoiceSyntax.Fa3 && source.Declaration.Profile != settings.Profile)
            diagnostics.Add(new InvoiceDiagnostic("INV-PROFILE-CHANGE", "The output guideline differs from the source. Validate against the explicitly selected target release.", "Guideline", OfficeDiagnosticSeverity.Information));
        byte[]? output = null;
        if (!diagnostics.HasErrors) {
            cancellationToken.ThrowIfCancellationRequested();
            try { output = InvoiceSerializer.Encode(source.Invoice, settings, null); }
            catch (InvalidDataException exception) {
                diagnostics.Add(new InvoiceDiagnostic("INV-CONVERSION-OUTPUT", exception.Message, "Target"));
            }
        }
        return new InvoiceConversionResult(output, diagnostics.ToList().AsReadOnly());
    }
}
