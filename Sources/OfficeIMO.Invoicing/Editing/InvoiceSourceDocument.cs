using OfficeIMO.Core.Internal;

namespace OfficeIMO.Invoicing;

/// <summary>Immutable CII/UBL source XML for bounded edits that retain unmapped extensions. Loading does not establish standards or business-rule compliance.</summary>
/// <remarks>
/// Loading captures a defensive copy with DTDs and external entities disabled, and rejects input over the size limit, 100,000 nodes,
/// 200,000 attributes or depth 128. <see cref="With"/> returns an edited copy; the loaded document never changes.
/// </remarks>
public sealed class InvoiceSourceDocument : IDisposable {
    /// <summary>Releases the document. Its in-memory model holds no open files or streams.</summary>
    public void Dispose() { }

    private readonly InvoicePreservedXml _source;
    private InvoiceSourceDocument(InvoicePreservedXml source, string? filePath) { _source = source; FilePath = filePath; }
    /// <summary>The file this document was loaded from or last saved to, or null.</summary>
    public string? FilePath { get; private set; }
    /// <summary>Source syntax. UBL includes Invoice and CreditNote roots.</summary>
    public InvoiceSyntax Syntax => _source.IsCii ? InvoiceSyntax.Cii : InvoiceSyntax.Ubl;
    /// <summary>Whether the source root is a UBL credit note.</summary>
    public bool IsUblCreditNote => _source.IsCreditNote;
    /// <summary>Whether XML Signature content is present. Signatures are not verified.</summary>
    public bool HasXmlSignature => _source.HasXmlSignature;
    /// <summary>Existing invoice number, or null when missing. Ambiguous or nested fields are rejected.</summary>
    public string? Number => _source.Read(InvoiceSourceField.DocumentId);
    /// <summary>Declared document type, without establishing compliance.</summary>
    public string? TypeCode => _source.Read(InvoiceSourceField.TypeCode);
    /// <summary>Declared profile guideline/customization identifier.</summary>
    public string? GuidelineId => _source.Read(InvoiceSourceField.GuidelineId);
    /// <summary>Declared invoice currency, without validating its monetary amounts.</summary>
    public string? Currency => _source.Read(InvoiceSourceField.CurrencyCode);
    /// <summary>Issue date for a format-102 CII date or plain ISO UBL date; null for other representations.</summary>
    public DateTime? IssueDate => _source.ReadDate(InvoiceSourceField.IssueDate);
    /// <summary>Existing payment due date in the supported date representation. UBL credit notes have no supported due-date edit contract.</summary>
    public DateTime? DueDate => IsUblCreditNote ? null : _source.ReadDate(InvoiceSourceField.DueDate);
    /// <summary>Existing buyer reference.</summary>
    public string? BuyerReference => _source.Read(InvoiceSourceField.BuyerReference);
    /// <summary>Existing remittance reference. Multiple UBL payment-means occurrences are ambiguous and rejected.</summary>
    public string? PaymentReference => _source.Read(InvoiceSourceField.PaymentReference);

    /// <summary>Loads a copy of CII or UBL invoice XML.</summary>
    /// <param name="bytes">Invoice XML; a byte array converts implicitly.</param>
    /// <param name="options">Input limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static InvoiceSourceDocument Load(ReadOnlyMemory<byte> bytes, InvoiceLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("Invoice", options?.OnReport, () => {
        byte[] captured = InvoiceLoadOptions.Snapshot(options).Capture(bytes);
        cancellationToken.ThrowIfCancellationRequested();
        return new InvoiceSourceDocument(InvoicePreservedXml.Load(captured), null);
    });

    /// <summary>Loads invoice XML from the stream's current position to its end. Consumes at most the input limit plus one byte and leaves the stream open.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Input limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static InvoiceSourceDocument Load(Stream stream, InvoiceLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("Invoice", options?.OnReport, () => {
        byte[] captured = InvoiceLoadOptions.Snapshot(options).Capture(stream, cancellationToken);
        return new InvoiceSourceDocument(InvoicePreservedXml.Load(captured), null);
    });

    /// <summary>Loads a file under the same limits. The file becomes the document's <see cref="FilePath"/>.</summary>
    /// <param name="path">Source file path.</param>
    /// <param name="options">Input limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static InvoiceSourceDocument Load(string path, InvoiceLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("Invoice", options?.OnReport, () => {
        byte[] captured = InvoiceLoadOptions.Snapshot(options).Capture(path, cancellationToken);
        return new InvoiceSourceDocument(InvoicePreservedXml.Load(captured), Path.GetFullPath(path));
    });

    /// <summary>Asynchronously loads CII or UBL XML from a file and binds the document to its full path.</summary>
    public static async Task<InvoiceSourceDocument> LoadAsync(string path, InvoiceLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        string fullPath = Path.GetFullPath(path);
        using var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete, 4096, useAsync: true);
        var document = await LoadAsync(stream, options, cancellationToken).ConfigureAwait(false);
        document.FilePath = fullPath;
        return document;
    }

    /// <summary>Asynchronously reads invoice XML from the current position through EOF. Leaves the stream open and reads at most the byte limit plus one.</summary>
    public static Task<InvoiceSourceDocument> LoadAsync(Stream stream, InvoiceLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadValueAsync("Invoice", options?.OnReport, async () => {
            byte[] captured = await InvoiceLoadOptions.Snapshot(options).CaptureAsync(stream, cancellationToken).ConfigureAwait(false);
            return new InvoiceSourceDocument(InvoicePreservedXml.Load(captured), null);
        });

    /// <summary>
    /// Returns a copy with the requested fields replaced; this document does not change. Replaces only existing, unique plaintext fields and
    /// changes nothing when any of them can't be replaced. Number changes do not infer payment-reference changes.
    /// </summary>
    /// <param name="edits">Fields to replace; null fields are kept.</param>
    /// <returns>The edited document, which keeps this document's <see cref="FilePath"/>. Validate the edited data against the intended standards release.</returns>
    /// <exception cref="InvoiceSourceEditException">A requested field is missing, nested, annotated, ambiguous, in an unsupported date form, or the XML is signed.</exception>
    public InvoiceSourceDocument With(InvoiceSourceEdits edits) {
        ArgumentNullException.ThrowIfNull(edits);
        var replacements = new List<InvoiceSourceScalarEdit>();
        void Add(InvoiceSourceField field, string? value) { if (value != null) replacements.Add(new InvoiceSourceScalarEdit(field, value)); }
        Add(InvoiceSourceField.DocumentId, edits.Number);
        Add(InvoiceSourceField.IssueDate, edits.IssueDate.HasValue ? FormatDate(edits.IssueDate.Value) : null);
        Add(InvoiceSourceField.DueDate, edits.DueDate.HasValue ? FormatDate(edits.DueDate.Value) : null);
        Add(InvoiceSourceField.BuyerReference, edits.BuyerReference);
        Add(InvoiceSourceField.PaymentReference, edits.PaymentReference);
        if (replacements.Count == 0) return this;
        try {
            return new(_source.Apply(replacements), FilePath);
        } catch (Exception exception) when (exception is InvalidDataException || exception is InvalidOperationException || exception is NotSupportedException || exception is System.Xml.XmlException || exception is ArgumentException) {
            string location = exception is InvoiceSourceFieldException fieldException ? fieldException.Field switch {
                InvoiceSourceField.DocumentId => "Number", InvoiceSourceField.IssueDate => "IssueDate", InvoiceSourceField.DueDate => "DueDate",
                InvoiceSourceField.BuyerReference => "BuyerReference", InvoiceSourceField.PaymentReference => "PaymentReference", _ => "Source"
            } : HasXmlSignature ? "Source.Signature" : "Source";
            throw new InvoiceSourceEditException(exception.Message, location, exception is InvoiceSourceFieldException { InnerException: { } cause } ? cause : exception);
        }
    }

    /// <summary>Saves the XML back to <see cref="FilePath"/>.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written.</returns>
    public OfficeConversionReport Save(InvoiceSourceSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(FilePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Saves the XML to a file, which becomes <see cref="FilePath"/>. Unedited documents are written byte for byte.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written.</returns>
    public OfficeConversionReport Save(string path, InvoiceSourceSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = InvoiceSourceSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath(FormatName, path, options, 1, _ => _source.ToBytes(), cancellationToken, requireAtomicReplacement: true);
        FilePath = report.OutputPath;
        return report;
    }

    /// <summary>Writes the XML to a stream, which stays open. A seekable stream is replaced and rewound. <see cref="FilePath"/> does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written.</returns>
    public OfficeConversionReport Save(Stream stream, InvoiceSourceSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = InvoiceSourceSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream(FormatName, stream, options, 1, _ => _source.ToBytes(), cancellationToken);
    }

    /// <summary>Asynchronously saves the XML back to <see cref="FilePath"/>.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written.</returns>
    public Task<OfficeConversionReport> SaveAsync(InvoiceSourceSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(FilePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the XML to a file, which becomes <see cref="FilePath"/>.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, InvoiceSourceSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = InvoiceSourceSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync(FormatName, path, options, 1, _ => _source.ToBytes(), cancellationToken, requireAtomicReplacement: true).ConfigureAwait(false);
        FilePath = report.OutputPath;
        return report;
    }

    /// <summary>Asynchronously writes the XML to a stream, which stays open. <see cref="FilePath"/> does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, InvoiceSourceSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = InvoiceSourceSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync(FormatName, stream, options, 1, _ => _source.ToBytes(), cancellationToken);
    }

    /// <summary>Returns a copy of the XML. Unedited documents are byte-identical; edited documents retain XML content using UTF-8, without preserving original lexical formatting.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the call.</param>
    public byte[] ToBytes(InvoiceSourceSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = InvoiceSourceSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(_source.ToBytes(), options);
    }

    private string FormatName => _source.IsCii ? "CII" : "UBL";
    private string FormatDate(DateTime date) => date.ToString(_source.IsCii ? "yyyyMMdd" : "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture);
}
