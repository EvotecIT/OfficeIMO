using OfficeIMO.Pdf;

namespace OfficeIMO.Invoicing.Pdf;

/// <summary>Captures a typed invoice once for visible PDF content and its embedded CII attachment.</summary>
public sealed partial class PdfInvoiceDocument {
    /// <summary>Generated page limit used when <see cref="PdfCreateOptions.MaxGeneratedPages"/> is not set: 100.</summary>
    public static int DefaultMaxGeneratedPages => 100;

    /// <summary>Generated output limit used when <see cref="PdfCreateOptions.MaxGeneratedOutputBytes"/> is not set: 32 MiB.</summary>
    public static long DefaultMaxGeneratedOutputBytes => 32L * 1024 * 1024;

    private readonly byte[] _xml;
    private readonly Invoice _invoice;
    private readonly PdfInvoiceAmounts _amounts;
    private readonly InvoicePdfLayoutOptions _layout;
    private readonly DateTimeOffset _capturedAt = DateTimeOffset.UtcNow;
    private string DocumentTitle => Label(_invoice.TypeCode switch {
        InvoiceDocumentTypes.CreditNote => InvoicePdfText.CreditNote,
        InvoiceDocumentTypes.PartialInvoice => InvoicePdfText.PartialInvoice,
        InvoiceDocumentTypes.CorrectedInvoice => InvoicePdfText.CorrectedInvoice,
        InvoiceDocumentTypes.PrepaymentInvoice => InvoicePdfText.PrepaymentInvoice,
        InvoiceDocumentTypes.SelfBilledInvoice => InvoicePdfText.SelfBilledInvoice,
        _ => InvoicePdfText.Invoice
    }) + " " + _invoice.Number;

    private PdfInvoiceDocument(byte[] xml, InvoiceXmlOptions contract, InvoicePdfLayoutOptions layout) {
        _xml = xml;
        _layout = layout.Snapshot();
        InvoiceReadResult parsed = InvoiceParser.Read(xml);
        if (!parsed.HasCompleteMapping) throw new InvalidDataException("Generated invoice cannot be represented completely for PDF presentation.");
        Profile = parsed.Declaration.Profile ?? throw new InvalidDataException("Generated invoice has no recognized profile.");
        Release = contract.Release;
        _invoice = parsed.Invoice;
        if (!InvoiceDocumentTypes.HasPresentationMapping(_invoice.TypeCode))
            throw new NotSupportedException("PDF invoice presentation supports document types 326, 380, 381, 384, 386 and 389.");
        _amounts = PdfInvoiceAmounts.Create(_invoice, Profile);
    }

    /// <summary>Creates an independent snapshot for a document type in <see cref="InvoiceDocumentTypes"/>. Later edits to the supplied invoice cannot change its PDF or XML.</summary>
    public static PdfInvoiceDocument Create(Invoice invoice, InvoiceXmlOptions contract, InvoicePdfLayoutOptions? layout = null) {
        ArgumentNullException.ThrowIfNull(contract);
        if (contract.Syntax != InvoiceSyntax.Cii)
            throw new NotSupportedException("Factur-X PDF authoring requires a CII output contract.");
        return new PdfInvoiceDocument(InvoiceSerializer.Write(invoice, contract), contract, layout ?? new InvoicePdfLayoutOptions());
    }

    /// <summary>Captured invoice number.</summary>
    public string Number => _invoice.Number;
    /// <summary>Captured CII authoring profile. Pass this value to <see cref="Create"/> when recapturing an edited model.</summary>
    public InvoiceProfile Profile { get; }
    /// <summary>Captured specification release. Preserve it when recapturing an edited model.</summary>
    public InvoiceSpecificationRelease Release { get; }
    /// <summary>Captured amount due in the document currency.</summary>
    public decimal PayableAmount => _amounts.PayableAmount;
    /// <summary>Returns a defensive copy of the exact CII bytes embedded in generated PDFs.</summary>
    public byte[] ToXmlBytes() => (byte[])_xml.Clone();
    /// <summary>Returns an independent editable model. After edits, call <see cref="Create"/> with an explicit contract preserving this snapshot's release and profile.</summary>
    public Invoice ToInvoice() => InvoiceParser.Read(_xml).Invoice;

    /// <summary>
    /// Composes the captured invoice as a PDF document. By default the exact CII XML is attached using Factur-X PDF/A-3 groundwork.
    /// Supported hybrid profiles are PDF/A-3a, PDF/A-3b and PDF/A-3u, optionally with PDF/UA-1.
    /// A PDF/A-3 compliance profile without identification metadata configures that requested conformance level.
    /// A PDF/UA-1 compliance profile without identification metadata configures PDF/UA-1 alongside the invoice carrier.
    /// Supply embedded fonts through the PDF options. Validate the exact output with PDF/A and invoice validators before claiming compliance.
    /// </summary>
    /// <param name="options">PDF creation settings, including the generated page and output byte limits. The invoice layout input limits still apply.</param>
    /// <param name="embedInvoiceXml">
    /// True attaches the CII XML as a Factur-X/ZUGFeRD hybrid invoice. False creates a presentation-only PDF,
    /// which rejects options that carry Factur-X/ZUGFeRD metadata, compliance settings or a <c>factur-x.xml</c> attachment.
    /// </param>
    /// <param name="cancellationToken">Token used to cancel composition.</param>
    /// <returns>The composed document. Its output size is bounded by <see cref="PdfCreateOptions.MaxGeneratedOutputBytes"/>, or <see cref="DefaultMaxGeneratedOutputBytes"/> when that is not set.</returns>
    public PdfDocument ToPdf(PdfCreateOptions? options = null, bool embedInvoiceXml = true,
        System.Threading.CancellationToken cancellationToken = default) =>
        ComposePdf(options, embedInvoiceXml, cancellationToken);

    /// <summary>Composes the captured invoice as a PDF and writes it to a file.</summary>
    /// <param name="path">Destination file path.</param>
    /// <param name="options">PDF creation settings, including the generated page and output byte limits. The invoice layout input limits still apply.</param>
    /// <param name="embedInvoiceXml">True attaches the CII XML as a Factur-X/ZUGFeRD hybrid invoice; false creates a presentation-only PDF.</param>
    /// <param name="cancellationToken">Token used to cancel composition.</param>
    /// <returns>The conversion report with the written page count and any rendering findings.</returns>
    /// <exception cref="InvalidDataException">The invoice exceeds an input limit of <see cref="InvoicePdfLayoutOptions"/>.</exception>
    public OfficeConversionReport SaveAsPdf(string path, PdfCreateOptions? options = null, bool embedInvoiceXml = true,
        System.Threading.CancellationToken cancellationToken = default) {
        if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("A destination path is required.", nameof(path));
        var timer = System.Diagnostics.Stopwatch.StartNew();
        byte[] pdf = RenderPdf(options, embedInvoiceXml, cancellationToken, out int? pages, out IReadOnlyList<PdfConversionWarning> warnings);
        File.WriteAllBytes(path, pdf);
        return PdfConversionEvidence.CreateReport("Invoice", warnings, path, timer.Elapsed, pages ?? 0);
    }

    /// <summary>Composes the captured invoice as a PDF and writes it to a caller-owned stream.</summary>
    /// <param name="stream">Writable destination stream; it is left open.</param>
    /// <param name="options">PDF creation settings, including the generated page and output byte limits. The invoice layout input limits still apply.</param>
    /// <param name="embedInvoiceXml">True attaches the CII XML as a Factur-X/ZUGFeRD hybrid invoice; false creates a presentation-only PDF.</param>
    /// <param name="cancellationToken">Token used to cancel composition.</param>
    /// <returns>The conversion report with the written page count and any rendering findings.</returns>
    /// <exception cref="InvalidDataException">The invoice exceeds an input limit of <see cref="InvoicePdfLayoutOptions"/>.</exception>
    public OfficeConversionReport SaveAsPdf(Stream stream, PdfCreateOptions? options = null, bool embedInvoiceXml = true,
        System.Threading.CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The destination stream must be writable.", nameof(stream));
        var timer = System.Diagnostics.Stopwatch.StartNew();
        byte[] pdf = RenderPdf(options, embedInvoiceXml, cancellationToken, out int? pages, out IReadOnlyList<PdfConversionWarning> warnings);
        stream.Write(pdf, 0, pdf.Length);
        return PdfConversionEvidence.CreateReport("Invoice", warnings, null, timer.Elapsed, pages ?? 0);
    }

    private byte[] RenderPdf(PdfCreateOptions? options, bool embedInvoiceXml, System.Threading.CancellationToken cancellationToken,
        out int? pageCount, out IReadOnlyList<PdfConversionWarning> warnings) {
        // The scope also sees findings recorded to a report the caller attached to the options.
        using var scope = new PdfOutputDiagnosticScope();
        PdfDocument document = ComposePdf(options, embedInvoiceXml, cancellationToken);
        byte[] pdf = document.SerializeBytes(cancellationToken, out pageCount);
        warnings = scope.Report.Warnings.ToArray();
        return pdf;
    }

    private PdfDocument ComposePdf(PdfCreateOptions? options, bool embedInvoiceXml, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_xml.Length > _layout.MaxInvoiceXmlBytes)
            throw new InvalidDataException("Invoice XML exceeds the configured PDF presentation input limit.");
        if (_invoice.Lines.Count > _layout.MaxInvoiceLines)
            throw new InvalidDataException("Invoice line count exceeds the configured PDF presentation limit.");
        foreach (InvoiceLine line in _invoice.Lines) {
            cancellationToken.ThrowIfCancellationRequested();
            if (LineText(line).Length > _layout.MaxLineTextCharacters)
                throw new InvalidDataException("Invoice line text exceeds the configured PDF presentation limit.");
        }
        if (!embedInvoiceXml && options != null &&
            (options.ElectronicInvoiceMetadata != null ||
             options.ComplianceProfile == PdfComplianceProfile.FacturX ||
             options.ComplianceProfile == PdfComplianceProfile.Zugferd ||
             options.EmbeddedFiles.Any(file => string.Equals(
                 file.FileName,
                 "factur-x.xml",
                 StringComparison.OrdinalIgnoreCase)))) {
            throw new ArgumentException(
                "Presentation-only PDF options cannot contain Factur-X/ZUGFeRD metadata or compliance settings. Call ToPdf with embedInvoiceXml set to true to create a hybrid electronic invoice.",
                nameof(options));
        }
        PdfCreateOptions configured = options?.Clone() ?? new PdfCreateOptions();
        // An invoice is small: unless the caller sets limits, composition stops at 100 pages and 32 MiB.
        configured.MaxGeneratedPages ??= DefaultMaxGeneratedPages;
        configured.MaxGeneratedOutputBytes ??= DefaultMaxGeneratedOutputBytes;
        // The caller's fallback groups apply when host fonts may be embedded; the default set covers multilingual labels.
        if (configured.TextFallbacks != PdfTextFallbackFeatures.None && configured.ResourcePolicy.AllowSystemFontEmbedding)
            configured.UseTextFallbacks(configured.TextFallbacks);
        if (configured.TextShapingProvider == null) configured.UseManagedTextShaping();
        if (embedInvoiceXml) {
            const string supportedProfiles = "Hybrid invoices support only PDF/A-3a, PDF/A-3b and PDF/A-3u, optionally with PDF/UA-1.";
            if (configured.PdfUaIdentification?.Part == 2 || configured.ComplianceProfile == PdfComplianceProfile.PdfUa2)
                throw new NotSupportedException(supportedProfiles + " PDF/UA-2 (PdfUa2) is not supported for hybrid invoices. Call ToPdf with embedInvoiceXml set to false for a PDF without invoice XML.");
            if (configured.ComplianceProfile is PdfComplianceProfile.PdfA2A or PdfComplianceProfile.PdfA2B
                or PdfComplianceProfile.PdfA2U or PdfComplianceProfile.PdfA4 or PdfComplianceProfile.PdfA4E
                or PdfComplianceProfile.PdfA4F or PdfComplianceProfile.PdfX1A2003 or PdfComplianceProfile.PdfX4)
                throw new NotSupportedException(supportedProfiles + " Requested compliance profile " + configured.ComplianceProfile + " is not supported for hybrid invoices. Call ToPdf with embedInvoiceXml set to false for a PDF without invoice XML.");
            if (configured.PdfUaIdentification == null && configured.ComplianceProfile == PdfComplianceProfile.PdfUa1)
                configured.ConfigurePdfUaGroundwork(PdfComplianceProfile.PdfUa1);
            if (configured.PdfAIdentification == null && configured.ComplianceProfile is
                PdfComplianceProfile.PdfA3A or PdfComplianceProfile.PdfA3B or PdfComplianceProfile.PdfA3U)
                configured.ConfigurePdfAGroundwork(configured.ComplianceProfile);
            // Preserve a supported archival target; reject unsupported invoice containers
            // instead of silently replacing the caller's requested profile.
            if (configured.PdfAIdentification is PdfAIdentification archival) {
                if (archival.Part != 3 || archival.Conformance is not ("A" or "B" or "U"))
                    throw new NotSupportedException(supportedProfiles + " PDF/A-4, PDF/A-4e and PDF/A-4f are not supported invoice containers. Call ToPdf with embedInvoiceXml set to false for a PDF without invoice XML.");
                configured.AddFacturXInvoiceXml(_xml, relationship: PdfAssociatedFileRelationship.Alternative);
            } else {
                configured.FacturX(_xml, relationship: PdfAssociatedFileRelationship.Alternative);
            }
            configured.SetEmbeddedFileModificationDate("factur-x.xml", _capturedAt);
        }
        if (!_layout.IncludePageIdentity && !configured.PageSetup.Footer.Show) {
            // Invoices that run over a page keep their page count visible without extra configuration.
            configured.PageSetup.Footer.Show = true;
            configured.PageSetup.Footer.Format = Label(InvoicePdfText.Page) + " {page} " + Label(InvoicePdfText.PageOf) + " {pages}";
            configured.PageSetup.Footer.Alignment = OfficeAlignment.Right;
            if (configured.PageSetup.Footer.Color == null) configured.PageSetup.Footer.Color = (_layout.Theme ?? new InvoicePdfTheme()).MutedText;
        }
        // The invoice language and its title identify the document to readers and assistive technology.
        configured.Language ??= _layout.Languages[0].Culture.Name;
        if (configured.ViewerPreferences?.DisplayDocTitle == null)
            configured.ConfigureViewerPreferences(preferences => preferences.DisplayDocTitle = true);
        PdfDocument document = PdfDocument.Create(configured);
        document.Meta(title: DocumentTitle, author: _invoice.Seller.Name);
        if (_layout.IncludePageIdentity) {
            if (_invoice.Number.Length > 80 || ContainsLineBreak(_invoice.Number))
                throw new InvalidDataException("Page identity requires a single-line invoice number up to 80 characters.");
            document.Compose(builder => builder.Page(page => page.Footer(footer => {
                Action<PdfFooterTextBuilder> identity = text => text.Text(_invoice.Number);
                Action<PdfFooterTextBuilder> count = text => text.Text(Label(InvoicePdfText.Page) + " ").CurrentPage().Text(" " + Label(InvoicePdfText.PageOf) + " ").TotalPages();
                footer.StyledZones(identity, null, count);
                if (configured.PageSetup.DifferentFirstPage) footer.FirstPageStyledZones(identity, null, count);
                if (configured.PageSetup.DifferentOddAndEvenPages) footer.EvenPagesStyledZones(identity, null, count);
            }).Content(Compose)));
        } else Compose(document.Content);
        return document;
    }
}
