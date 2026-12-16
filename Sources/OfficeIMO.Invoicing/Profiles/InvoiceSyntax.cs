namespace OfficeIMO.Invoicing;

/// <summary>Supported XML syntax families, independently of the declared invoice profile.</summary>
public enum InvoiceSyntax {
    /// <summary>UN/CEFACT CrossIndustryInvoice namespace 100.</summary>
    Cii,
    /// <summary>OASIS UBL Invoice or CreditNote namespace 2.</summary>
    Ubl,
    /// <summary>Polish KSeF FA(3) structured invoice, schema 1-0E, variant 3. It has no EN profile or specification release.</summary>
    Fa3
}
