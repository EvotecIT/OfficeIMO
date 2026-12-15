namespace OfficeIMO.Invoicing;

/// <summary>Captures up to five independent source-field replacements for <see cref="InvoiceSourceDocument.With"/>. Null means retain the field; no field is inserted or removed.</summary>
public sealed class InvoiceSourceEdits {
    /// <summary>Creates a captured edit request. Dates use their calendar day; time and timezone are ignored. Text replacements must contain 1 to 4096 characters.</summary>
    public InvoiceSourceEdits(string? number = null, DateTime? issueDate = null, DateTime? dueDate = null, string? buyerReference = null, string? paymentReference = null) {
        Number = Capture(number, nameof(number)); IssueDate = issueDate?.Date; DueDate = dueDate?.Date;
        BuyerReference = Capture(buyerReference, nameof(buyerReference)); PaymentReference = Capture(paymentReference, nameof(paymentReference));
    }
    /// <summary>Maximum characters in one replacement text value.</summary>
    public static int MaxTextCharacters => 4096;
    /// <summary>Replacement invoice number. Payment/reference fields are changed only when separately supplied.</summary>
    public string? Number { get; }
    /// <summary>Replacement issue date.</summary>
    public DateTime? IssueDate { get; }
    /// <summary>Replacement payment due date.</summary>
    public DateTime? DueDate { get; }
    /// <summary>Replacement buyer reference.</summary>
    public string? BuyerReference { get; }
    /// <summary>Replacement remittance reference.</summary>
    public string? PaymentReference { get; }
    private static string? Capture(string? value, string name) {
        if (value == null) return null;
        if (string.IsNullOrWhiteSpace(value) || value.Length > MaxTextCharacters) throw new ArgumentException("Replacement text requires 1 to 4096 nonempty characters.", name);
        System.Xml.XmlConvert.VerifyXmlChars(value);
        return value;
    }
}

/// <summary>Thrown by <see cref="InvoiceSourceDocument.With"/> when a requested field can't be replaced safely. The source document is unchanged.</summary>
public sealed class InvoiceSourceEditException : InvalidOperationException {
    internal InvoiceSourceEditException(string message, string location, Exception innerException) : base(message, innerException) => Location = location;
    /// <summary>The field that blocked the edit, such as <c>Number</c> or <c>PaymentReference</c>; <c>Source.Signature</c> for signed XML, or <c>Source</c>.</summary>
    public string Location { get; }
}
