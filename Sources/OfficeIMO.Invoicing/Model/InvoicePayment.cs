namespace OfficeIMO.Invoicing;

/// <summary>One occurrence of payment instructions, a credit transfer account, card, or direct debit data.</summary>
[PowerForge.Fluent.Fluent]
public sealed class InvoicePayment {
    /// <summary>UNCL 4461 payment means code (BT-81), for example 58 for SEPA credit transfer.</summary>
    public string MeansCode { get; set; } = string.Empty;
    /// <summary>Payment means text (BT-82).</summary>
    public string? MeansText { get; set; }
    /// <summary>Remittance information (BT-83).</summary>
    public string? Reference { get; set; }
    /// <summary>Credit transfer account carried by this payment-means occurrence (BG-17).</summary>
    public InvoiceBankAccount? Account { get; set; }
    /// <summary>Card primary account number; only the last four to six digits (BT-87).</summary>
    public string? CardNumber { get; set; }
    /// <summary>Card network or brand identifier carried by the source syntax.</summary>
    public string? CardNetworkId { get; set; }
    /// <summary>Card holder name (BT-88).</summary>
    public string? CardHolder { get; set; }
    /// <summary>Direct debit mandate reference (BT-89).</summary>
    public string? MandateReference { get; set; }
    /// <summary>Bank-assigned creditor identifier (BT-90).</summary>
    public string? CreditorIdentifier { get; set; }
    /// <summary>Debited account identifier (BT-91).</summary>
    public string? DebitedAccount { get; set; }
}

/// <summary>Payee credit transfer account.</summary>
[PowerForge.Fluent.Fluent]
public sealed class InvoiceBankAccount {
    /// <summary>IBAN or local account identifier (BT-84).</summary>
    public string Identifier { get; set; } = string.Empty;
    /// <summary>Whether CII should emit IBANID rather than a proprietary account identifier.</summary>
    public bool IsIban { get; set; } = true;
    /// <summary>Account name (BT-85).</summary>
    public string? Name { get; set; }
    /// <summary>Payment service provider identifier, such as a BIC (BT-86).</summary>
    public string? ProviderIdentifier { get; set; }
}
