using System.Globalization;
using OfficeIMO.Pdf;

namespace OfficeIMO.Invoicing.Pdf;

/// <summary>Invoice values that can be compared with text in a selected PDF region.</summary>
public enum PdfInvoicePresentationField {
    /// <summary>Invoice identifier (BT-1).</summary>
    Number,
    /// <summary>Invoice issue date (BT-2).</summary>
    IssueDate,
    /// <summary>Invoice currency code (BT-5).</summary>
    Currency,
    /// <summary>Seller name (BT-27).</summary>
    SellerName,
    /// <summary>Buyer name (BT-44).</summary>
    BuyerName,
    /// <summary>Total including VAT (BT-112).</summary>
    TaxInclusiveTotal,
    /// <summary>Amount due (BT-115).</summary>
    PayableAmount
}

/// <summary>Outcome of comparing one field with its embedded invoice value.</summary>
public enum PdfInvoicePresentationStatus {
    /// <summary>The extracted text represents the value declared in the invoice.</summary>
    Match,
    /// <summary>Both values were readable and differ.</summary>
    Mismatch,
    /// <summary>A value was absent or the selected text could not be interpreted.</summary>
    Unresolved
}

/// <summary>Text and XML evidence for one comparison.</summary>
public sealed class PdfInvoicePresentationComparison {
    internal PdfInvoicePresentationComparison(PdfInvoicePresentationField field, PdfPageRegion region,
        string? invoiceValue, string pdfText, PdfInvoicePresentationStatus status) {
        Field = field;
        Region = region;
        InvoiceValue = invoiceValue;
        PdfText = pdfText;
        Status = status;
    }

    /// <summary>Business field being compared.</summary>
    public PdfInvoicePresentationField Field { get; }
    /// <summary>Location selected on the PDF page.</summary>
    public PdfPageRegion Region { get; }
    /// <summary>Value declared in the embedded invoice, using invariant formatting.</summary>
    public string? InvoiceValue { get; }
    /// <summary>Text extracted from the selected region.</summary>
    public string PdfText { get; }
    /// <summary>Comparison outcome for this field.</summary>
    public PdfInvoicePresentationStatus Status { get; }
}

/// <summary>Compares selected text on a hybrid invoice with its embedded CII data.</summary>
public static class PdfInvoicePresentation {
    /// <summary>Compares values in caller-selected regions with the invoice XML named by the PDF's metadata.</summary>
    /// <remarks>Select a region containing only the value. Cross-boundary text runs are unresolved.
    /// A unique, completely mapped CII attachment is required. Invalid container or XML data throws before comparison.
    /// Extracted text cannot establish that the text is unobscured in every viewer.</remarks>
    public static IReadOnlyList<PdfInvoicePresentationComparison> CompareText(PdfDocument document,
        IReadOnlyDictionary<PdfInvoicePresentationField, PdfPageRegion> fields, CultureInfo culture) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(fields);
        ArgumentNullException.ThrowIfNull(culture);
        if (fields.Count == 0) throw new ArgumentException("Supply at least one invoice field region.", nameof(fields));
        Invoice invoice = ReadEmbeddedCii(document);
        var comparisons = new List<PdfInvoicePresentationComparison>(fields.Count);
        foreach (var selection in fields) {
            PdfPageRegion region = selection.Value ?? throw new ArgumentException("A field region cannot be null.", nameof(fields));
            string? expected = selection.Key switch {
                PdfInvoicePresentationField.Number => invoice.Number,
                PdfInvoicePresentationField.IssueDate => invoice.IssueDate == default
                    ? null : invoice.IssueDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                PdfInvoicePresentationField.Currency => invoice.Currency,
                PdfInvoicePresentationField.SellerName => invoice.Seller.Name,
                PdfInvoicePresentationField.BuyerName => invoice.Buyer.Name,
                PdfInvoicePresentationField.TaxInclusiveTotal => invoice.DeclaredTotals?.TaxInclusiveTotal?.ToString(CultureInfo.InvariantCulture),
                PdfInvoicePresentationField.PayableAmount => invoice.DeclaredTotals?.PayableAmount?.ToString(CultureInfo.InvariantCulture),
                _ => throw new ArgumentOutOfRangeException(nameof(fields), "Unknown invoice presentation field.")
            };
            string actual = document.TextEditor.InspectContained(region)?.Text ?? string.Empty;
            comparisons.Add(new PdfInvoicePresentationComparison(selection.Key, region, expected, actual,
                CompareValue(selection.Key, expected, actual, invoice.Currency, culture)));
        }
        return comparisons.AsReadOnly();
    }

    private static Invoice ReadEmbeddedCii(PdfDocument document) {
        PdfDocumentInfo info = document.Inspect();
        string? filename = info.XmpMetadata?.ElectronicInvoiceDocumentFileName;
        if (string.IsNullOrEmpty(filename)) throw new InvalidDataException("The PDF does not declare an embedded invoice filename.");
        PdfAttachmentInfo[] matches = info.Attachments.Where(item =>
            string.Equals(item.FileName, filename, StringComparison.Ordinal) ||
            string.Equals(item.UnicodeFileName, filename, StringComparison.Ordinal)).ToArray();
        if (matches.Length == 0 || matches.Any(item => item.FileSpecObjectNumber <= 0 || item.EmbeddedFileObjectNumber <= 0) ||
            matches.Select(item => (item.FileSpecObjectNumber, item.EmbeddedFileObjectNumber)).Distinct().Count() != 1)
            throw new InvalidDataException("The PDF does not identify a unique invoice XML attachment.");
        InvoiceReadResult result = InvoiceParser.Read(document.Attachments.Extract(matches[0], new InvoiceLoadOptions().MaxInputBytes).Bytes);
        if (result.Declaration.Syntax != InvoiceSyntax.Cii || !result.HasCompleteMapping)
            throw new InvalidDataException("The embedded attachment does not have a supported, completely mapped CII invoice.");
        return result.Invoice;
    }

    private static PdfInvoicePresentationStatus CompareValue(PdfInvoicePresentationField field, string? expected,
        string actual, string currency, CultureInfo culture) {
        if (expected is null || string.IsNullOrWhiteSpace(expected) || string.IsNullOrWhiteSpace(actual)) return PdfInvoicePresentationStatus.Unresolved;
        bool equal;
        switch (field) {
            case PdfInvoicePresentationField.IssueDate:
                // Exports print ISO dates, or the short date of the culture they were given.
                if (!DateTime.TryParseExact(actual.Trim(), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime actualDate) &&
                    (culture.Equals(CultureInfo.InvariantCulture) ||
                     !DateTime.TryParseExact(actual.Trim(), "d", culture, DateTimeStyles.None, out actualDate))) return PdfInvoicePresentationStatus.Unresolved;
                equal = actualDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) == expected;
                break;
            case PdfInvoicePresentationField.TaxInclusiveTotal:
            case PdfInvoicePresentationField.PayableAmount:
                return CompareAmount(expected, actual, currency, culture);
            default:
                equal = string.Equals(NormalizeWhitespace(expected), NormalizeWhitespace(actual), StringComparison.Ordinal);
                break;
        }
        return equal ? PdfInvoicePresentationStatus.Match : PdfInvoicePresentationStatus.Mismatch;
    }

    private static PdfInvoicePresentationStatus CompareAmount(string expected, string actual, string currency, CultureInfo culture) {
        string number = actual.Trim();
        string? currencySuffix = null;
        if (number.Length > 4 && char.IsWhiteSpace(number[number.Length - 4])) {
            string suffix = number.Substring(number.Length - 3);
            if (suffix.All(static c => c is >= 'A' and <= 'Z')) {
                currencySuffix = suffix;
                number = number.Substring(0, number.Length - 4);
            }
        }
        const NumberStyles amountStyles = NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint | NumberStyles.AllowThousands;
        number = number.Trim();
        // Cultures such as fr-FR group digits with a narrow no-break space, which text extraction reads as an
        // ordinary space and producers often print as a no-break space; any space then stands for the group separator.
        string groupSeparator = culture.NumberFormat.NumberGroupSeparator;
        if (groupSeparator.Length == 1 && char.IsWhiteSpace(groupSeparator[0])) {
            number = new string(number.Select(c => char.IsWhiteSpace(c) ? groupSeparator[0] : c).ToArray());
        }
        if (!decimal.TryParse(number, amountStyles, culture, out decimal amount) ||
            !HasExactAmountSpelling(number, amount, culture) ||
            (currencySuffix is not null && string.IsNullOrWhiteSpace(currency))) return PdfInvoicePresentationStatus.Unresolved;
        return (currencySuffix is null || currencySuffix == currency) && amount == decimal.Parse(expected, CultureInfo.InvariantCulture)
            ? PdfInvoicePresentationStatus.Match : PdfInvoicePresentationStatus.Mismatch;
    }

    private static bool HasExactAmountSpelling(string source, decimal value, CultureInfo culture) {
        string separator = culture.NumberFormat.NumberDecimalSeparator;
        int point = source.IndexOf(separator, StringComparison.Ordinal);
        if (point >= 0) {
            int fractionStart = point + separator.Length;
            if (fractionStart == source.Length) return false;
            int end = source.Length;
            while (end > fractionStart && source[end - 1] == '0') end--;
            source = source.Substring(0, end == fractionStart ? point : end);
        }
        // Decimal parsing accepts inconsistent digit groups and can round excess precision.
        // Require the printed value to agree exactly, allowing standard grouping or no grouping.
        return source == value.ToString("0.############################", culture) ||
            source == value.ToString("#,##0.############################", culture);
    }

    private static string NormalizeWhitespace(string text) =>
        string.Join(" ", text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
}
