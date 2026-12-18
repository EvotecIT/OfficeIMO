namespace OfficeIMO.Invoicing;

/// <summary>Editable semantic invoice shared by XML writers and presentation adapters.</summary>
[PowerForge.Fluent.Fluent]
public sealed class Invoice {
    /// <summary>Adds a line, assigning an unused positive numeric identifier when its identifier is empty.</summary>
    /// <param name="line">Caller-created line. An explicit duplicate identifier is rejected before the collection changes.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added line.</returns>
    [PowerForge.Fluent.FluentMutator("Line")]
    public InvoiceLine AddLine(InvoiceLine line, int? index = null) {
        ArgumentNullException.ThrowIfNull(line);
        if (index is int position && (position < 0 || position > _lines.Count)) throw new ArgumentOutOfRangeException(nameof(index), position, "Index must be between 0 and the number of lines.");
        var identifiers = new HashSet<string>(Lines.Select(item => item.Id), StringComparer.Ordinal);
        if (string.IsNullOrWhiteSpace(line.Id)) {
            int number = 1;
            while (identifiers.Contains(number.ToString(System.Globalization.CultureInfo.InvariantCulture))) number++;
            line.Id = number.ToString(System.Globalization.CultureInfo.InvariantCulture);
        } else if (identifiers.Contains(line.Id)) {
            throw new ArgumentException("An invoice line with this identifier already exists.", nameof(line));
        }
        return InvoiceChildList.Add(_lines, line, index, nameof(line));
    }

    /// <summary>Removes source-declared amounts so subsequent validation and serialization use calculated line, tax and document amounts.</summary>
    public void ClearDeclaredAmounts() {
        DeclaredTotals = null;
        _declaredTaxes.Clear();
        TaxAmountInAccountingCurrency = null;
        foreach (var line in Lines) line.DeclaredNetAmount = null;
    }
    private string _currency = "EUR";
    private string? _taxCurrency;
    /// <summary>Seller-assigned invoice number (BT-1).</summary>
    public string Number { get; set; } = string.Empty;
    /// <summary>Issue date, without a time or timezone (BT-2).</summary>
    public DateTime IssueDate { get; set; }
    /// <summary>UNCL 1001 document type, normally 380 for an invoice or 381 for a credit note.</summary>
    public string TypeCode { get; set; } = "380";
    /// <summary>ISO 4217 invoice currency (BT-5). Changing it invalidates any accounting-currency VAT amount.</summary>
    public string Currency {
        get => _currency;
        set { if (_currency != value) TaxAmountInAccountingCurrency = null; _currency = value; }
    }
    /// <summary>Business process identifier (BT-23), distinct from the selected guideline.</summary>
    public string? BusinessProcessId { get; set; }
    /// <summary>Buyer routing reference, including a Leitweg-ID where required (BT-10).</summary>
    public string? BuyerReference { get; set; }
    /// <summary>Seller (BG-4).</summary>
    public InvoiceParty Seller { get; set; } = new InvoiceParty();
    /// <summary>Buyer (BG-7).</summary>
    public InvoiceParty Buyer { get; set; } = new InvoiceParty();
    /// <summary>Payee when different from the seller (BG-10).</summary>
    public InvoiceParty? Payee { get; set; }
    /// <summary>Seller's tax representative (BG-11).</summary>
    public InvoiceParty? TaxRepresentative { get; set; }
    /// <summary>Delivery recipient, address, location identifier and date (BG-13).</summary>
    public InvoiceDelivery? Delivery { get; set; }
    /// <summary>Invoice period (BG-14).</summary>
    public InvoicePeriod? Period { get; set; }
    /// <summary>Tax point date (BT-7).</summary>
    public DateTime? TaxPointDate { get; set; }
    /// <summary>Tax point date code when the actual date is not known (BT-8).</summary>
    public string? TaxPointDateCode { get; set; }
    /// <summary>Project reference (BT-11).</summary>
    public string? ProjectReference { get; set; }
    /// <summary>Contract reference (BT-12).</summary>
    public string? ContractReference { get; set; }
    /// <summary>Purchase order reference (BT-13).</summary>
    public string? PurchaseOrderReference { get; set; }
    /// <summary>Sales order reference (BT-14).</summary>
    public string? SalesOrderReference { get; set; }
    /// <summary>Receiving advice reference (BT-15).</summary>
    public string? ReceivingAdviceReference { get; set; }
    /// <summary>Despatch advice reference (BT-16).</summary>
    public string? DespatchAdviceReference { get; set; }
    /// <summary>Tender or lot reference (BT-17).</summary>
    public string? TenderReference { get; set; }
    /// <summary>Buyer accounting reference (BT-19).</summary>
    public string? AccountingReference { get; set; }
    /// <summary>Invoiced object identifier (BT-18).</summary>
    public InvoiceIdentifier? ObjectIdentifier { get; set; }
    private readonly List<InvoiceNote> _notes = new List<InvoiceNote>();
    /// <summary>Free text notes, optionally classified by subject (BG-1).</summary>
    public IReadOnlyList<InvoiceNote> Notes => _notes;
    internal List<InvoiceNote> NoteList => _notes;

    /// <summary>Adds an item to <see cref="Notes"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="note">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("Note")]
    public InvoiceNote AddNote(InvoiceNote note, int? index = null) => InvoiceChildList.Add(_notes, note, index, nameof(note));
    /// <summary>Removes an item from <see cref="Notes"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveNote(InvoiceNote note) => InvoiceChildList.Remove(_notes, note, nameof(note));
    private readonly List<InvoiceReference> _precedingInvoices = new List<InvoiceReference>();
    /// <summary>Preceding invoice references (BG-3).</summary>
    public IReadOnlyList<InvoiceReference> PrecedingInvoices => _precedingInvoices;
    internal List<InvoiceReference> PrecedingInvoiceList => _precedingInvoices;

    /// <summary>Adds an item to <see cref="PrecedingInvoices"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="precedingInvoice">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("PrecedingInvoice")]
    public InvoiceReference AddPrecedingInvoice(InvoiceReference precedingInvoice, int? index = null) => InvoiceChildList.Add(_precedingInvoices, precedingInvoice, index, nameof(precedingInvoice));
    /// <summary>Removes an item from <see cref="PrecedingInvoices"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemovePrecedingInvoice(InvoiceReference precedingInvoice) => InvoiceChildList.Remove(_precedingInvoices, precedingInvoice, nameof(precedingInvoice));
    private readonly List<InvoiceSupportingDocument> _supportingDocuments = new List<InvoiceSupportingDocument>();
    /// <summary>Additional supporting documents (BG-24).</summary>
    public IReadOnlyList<InvoiceSupportingDocument> SupportingDocuments => _supportingDocuments;
    internal List<InvoiceSupportingDocument> SupportingDocumentList => _supportingDocuments;

    /// <summary>Adds an item to <see cref="SupportingDocuments"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="supportingDocument">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("SupportingDocument")]
    public InvoiceSupportingDocument AddSupportingDocument(InvoiceSupportingDocument supportingDocument, int? index = null) => InvoiceChildList.Add(_supportingDocuments, supportingDocument, index, nameof(supportingDocument));
    /// <summary>Removes an item from <see cref="SupportingDocuments"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveSupportingDocument(InvoiceSupportingDocument supportingDocument) => InvoiceChildList.Remove(_supportingDocuments, supportingDocument, nameof(supportingDocument));
    private readonly List<InvoiceLine> _lines = new List<InvoiceLine>();
    /// <summary>Invoice lines (BG-25).</summary>
    public IReadOnlyList<InvoiceLine> Lines => _lines;
    internal List<InvoiceLine> LineList => _lines;
    /// <summary>Removes a line.</summary>
    /// <returns>True when the line was found and removed.</returns>
    public bool RemoveLine(InvoiceLine line) => InvoiceChildList.Remove(_lines, line, nameof(line));
    private readonly List<InvoiceAllowanceCharge> _allowancesAndCharges = new List<InvoiceAllowanceCharge>();
    /// <summary>Document-level allowances and charges (BG-20/BG-21).</summary>
    public IReadOnlyList<InvoiceAllowanceCharge> AllowancesAndCharges => _allowancesAndCharges;
    internal List<InvoiceAllowanceCharge> AllowanceChargeList => _allowancesAndCharges;

    /// <summary>Adds an item to <see cref="AllowancesAndCharges"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="allowanceCharge">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("AllowanceCharge")]
    public InvoiceAllowanceCharge AddAllowanceCharge(InvoiceAllowanceCharge allowanceCharge, int? index = null) => InvoiceChildList.Add(_allowancesAndCharges, allowanceCharge, index, nameof(allowanceCharge));
    /// <summary>Removes an item from <see cref="AllowancesAndCharges"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveAllowanceCharge(InvoiceAllowanceCharge allowanceCharge) => InvoiceChildList.Remove(_allowancesAndCharges, allowanceCharge, nameof(allowanceCharge));
    private readonly List<InvoicePayment> _payments = new List<InvoicePayment>();
    /// <summary>Payment instruction occurrences (BG-16), retained independently so conflicting descriptions and references are not collapsed.</summary>
    public IReadOnlyList<InvoicePayment> Payments => _payments;
    internal List<InvoicePayment> PaymentList => _payments;

    /// <summary>Adds an item to <see cref="Payments"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="payment">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("Payment")]
    public InvoicePayment AddPayment(InvoicePayment payment, int? index = null) => InvoiceChildList.Add(_payments, payment, index, nameof(payment));
    /// <summary>Removes an item from <see cref="Payments"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemovePayment(InvoicePayment payment) => InvoiceChildList.Remove(_payments, payment, nameof(payment));
    /// <summary>Invoice-level remittance reference retained when no payment instruction is present.</summary>
    public string? PaymentReference { get; set; }
    /// <summary>Bank-assigned creditor identifier retained independently of payment instructions.</summary>
    public string? CreditorIdentifier { get; set; }
    /// <summary>Invoice-level direct-debit mandate retained when no payment instruction is present.</summary>
    public string? DirectDebitMandateReference { get; set; }
    /// <summary>Payment terms (BT-20).</summary>
    public string? PaymentTerms { get; set; }
    /// <summary>Payment due date (BT-9).</summary>
    public DateTime? DueDate { get; set; }
    /// <summary>Amount already paid (BT-113).</summary>
    public decimal PrepaidAmount { get; set; }
    /// <summary>Explicit rounding adjustment to the amount due (BT-114).</summary>
    public decimal RoundingAmount { get; set; }
    /// <summary>Accounting currency for VAT reporting (BT-6). Changing an established currency invalidates its VAT amount.</summary>
    public string? TaxCurrency {
        get => _taxCurrency;
        set { if (_taxCurrency != null && _taxCurrency != value) TaxAmountInAccountingCurrency = null; _taxCurrency = value; }
    }
    /// <summary>VAT total in the accounting currency (BT-111), supplied with an explicit tax currency.</summary>
    public decimal? TaxAmountInAccountingCurrency { get; set; }
    /// <summary>Totals declared by a source document, retained for validation rather than silently recalculated on import.</summary>
    public InvoiceDeclaredTotals? DeclaredTotals { get; set; }
    private readonly List<InvoiceDeclaredTax> _declaredTaxes = new List<InvoiceDeclaredTax>();
    /// <summary>VAT breakdowns declared by a source document (BG-23).</summary>
    public IReadOnlyList<InvoiceDeclaredTax> DeclaredTaxes => _declaredTaxes;
    internal List<InvoiceDeclaredTax> DeclaredTaxList => _declaredTaxes;

    /// <summary>Adds an item to <see cref="DeclaredTaxes"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="declaredTax">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("DeclaredTax")]
    public InvoiceDeclaredTax AddDeclaredTax(InvoiceDeclaredTax declaredTax, int? index = null) => InvoiceChildList.Add(_declaredTaxes, declaredTax, index, nameof(declaredTax));
    /// <summary>Removes an item from <see cref="DeclaredTaxes"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveDeclaredTax(InvoiceDeclaredTax declaredTax) => InvoiceChildList.Remove(_declaredTaxes, declaredTax, nameof(declaredTax));
}
