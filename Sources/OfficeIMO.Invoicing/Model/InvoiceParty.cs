namespace OfficeIMO.Invoicing;

/// <summary>Business identifier and its optional issuing scheme.</summary>
[PowerForge.Fluent.Fluent]
public sealed class InvoiceIdentifier {
    /// <summary>Creates an identifier.</summary>
    public InvoiceIdentifier(string value, string? schemeId = null) { Value = value; SchemeId = schemeId; }
    /// <summary>Identifier value.</summary>
    public string Value { get; set; }
    /// <summary>Identifier scheme, such as an ISO 6523 ICD or electronic address scheme code.</summary>
    public string? SchemeId { get; set; }
}

/// <summary>Semantic role of a party tax-registration scheme.</summary>
public enum InvoiceTaxRegistrationKind {
    /// <summary>An arbitrary scheme whose literal identifier must be preserved.</summary>
    Other,
    /// <summary>A VAT registration.</summary>
    Vat,
    /// <summary>A non-VAT fiscal registration.</summary>
    Fiscal
}

/// <summary>A party tax registration with its explicit scheme and semantic role.</summary>
[PowerForge.Fluent.Fluent]
public sealed class InvoiceTaxRegistration {
    /// <summary>Canonical scheme used for VAT registrations in the semantic model and UBL.</summary>
    public const string VatScheme = "VAT";
    /// <summary>Canonical scheme used for non-VAT fiscal registrations in the semantic model and UBL.</summary>
    public const string TaxScheme = "TAX";
    /// <summary>Creates a registration, interpreting VAT and TAX as the canonical semantic aliases.</summary>
    public InvoiceTaxRegistration(string identifier, string schemeId) : this(identifier, schemeId,
        schemeId == VatScheme ? InvoiceTaxRegistrationKind.Vat :
        schemeId == TaxScheme ? InvoiceTaxRegistrationKind.Fiscal : InvoiceTaxRegistrationKind.Other) { }
    /// <summary>Creates a registration with an explicit semantic role, allowing a literal VAT or TAX scheme to remain arbitrary.</summary>
    public InvoiceTaxRegistration(string identifier, string schemeId, InvoiceTaxRegistrationKind kind) {
        Identifier = identifier;
        SchemeId = schemeId;
        Kind = kind;
    }
    /// <summary>Registration identifier.</summary>
    public string Identifier { get; set; }
    /// <summary>Registration scheme. VAT and TAX are canonical aliases; other values retain their source meaning.</summary>
    public string SchemeId { get; set; }
    /// <summary>Semantic role used when a target syntax has reserved VAT or fiscal aliases.</summary>
    public InvoiceTaxRegistrationKind Kind { get; set; }
}

/// <summary>Postal address (BG-5/BG-8/BG-12/BG-15).</summary>
[PowerForge.Fluent.Fluent]
public sealed class InvoiceAddress {
    /// <summary>First address line.</summary>
    public string? Line1 { get; set; }
    /// <summary>Second address line.</summary>
    public string? Line2 { get; set; }
    /// <summary>Third address line.</summary>
    public string? Line3 { get; set; }
    /// <summary>City name.</summary>
    public string? City { get; set; }
    /// <summary>Post code.</summary>
    public string? PostCode { get; set; }
    /// <summary>Country subdivision.</summary>
    public string? Subdivision { get; set; }
    /// <summary>ISO 3166-1 alpha-2 country code.</summary>
    public string CountryCode { get; set; } = string.Empty;
}

/// <summary>Contact details (BG-6/BG-9).</summary>
[PowerForge.Fluent.Fluent]
public sealed class InvoiceContact {
    /// <summary>Contact point or person's name.</summary>
    public string? Name { get; set; }
    /// <summary>Telephone number.</summary>
    public string? Telephone { get; set; }
    /// <summary>Email address.</summary>
    public string? Email { get; set; }
}

/// <summary>Party identity, registration, address and contact information.</summary>
[PowerForge.Fluent.Fluent]
public sealed class InvoiceParty {
    /// <summary>Legal name.</summary>
    public string Name { get; set; } = string.Empty;
    /// <summary>Trading name.</summary>
    public string? TradingName { get; set; }
    /// <summary>Additional legal information (BT-33 for a seller).</summary>
    public string? LegalInformation { get; set; }
    private readonly List<InvoiceIdentifier> _identifiers = new List<InvoiceIdentifier>();
    /// <summary>Business identifiers.</summary>
    public IReadOnlyList<InvoiceIdentifier> Identifiers => _identifiers;
    internal List<InvoiceIdentifier> IdentifierList => _identifiers;

    /// <summary>Adds an item to <see cref="Identifiers"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="identifier">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("Identifier")]
    public InvoiceIdentifier AddIdentifier(InvoiceIdentifier identifier, int? index = null) => InvoiceChildList.Add(_identifiers, identifier, index, nameof(identifier));
    /// <summary>Removes an item from <see cref="Identifiers"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveIdentifier(InvoiceIdentifier identifier) => InvoiceChildList.Remove(_identifiers, identifier, nameof(identifier));
    /// <summary>Legal registration identifier.</summary>
    public InvoiceIdentifier? LegalRegistration { get; set; }
    private readonly List<InvoiceTaxRegistration> _taxRegistrations = new List<InvoiceTaxRegistration>();
    /// <summary>Tax registrations, preserving every occurrence and arbitrary source scheme.</summary>
    public IReadOnlyList<InvoiceTaxRegistration> TaxRegistrations => _taxRegistrations;
    internal List<InvoiceTaxRegistration> TaxRegistrationList => _taxRegistrations;

    /// <summary>Adds an item to <see cref="TaxRegistrations"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="taxRegistration">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("TaxRegistration")]
    public InvoiceTaxRegistration AddTaxRegistration(InvoiceTaxRegistration taxRegistration, int? index = null) => InvoiceChildList.Add(_taxRegistrations, taxRegistration, index, nameof(taxRegistration));
    /// <summary>Removes an item from <see cref="TaxRegistrations"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveTaxRegistration(InvoiceTaxRegistration taxRegistration) => InvoiceChildList.Remove(_taxRegistrations, taxRegistration, nameof(taxRegistration));
    /// <summary>Electronic address with an explicit address scheme.</summary>
    public InvoiceIdentifier? ElectronicAddress { get; set; }
    /// <summary>Postal address.</summary>
    public InvoiceAddress Address { get; set; } = new InvoiceAddress();
    /// <summary>Contact information.</summary>
    public InvoiceContact? Contact { get; set; }
}
