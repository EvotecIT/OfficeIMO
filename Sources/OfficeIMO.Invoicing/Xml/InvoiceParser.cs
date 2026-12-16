using System.Xml.Linq;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Invoicing;

/// <summary>Bounded native invoice parser with explicit unsupported-data reporting.</summary>
public static partial class InvoiceParser {
    private static readonly XNamespace Ram = InvoiceXml.Ram;
    private static readonly XNamespace Rsm = InvoiceXml.Rsm;
    private static readonly XNamespace Udt = "urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100";
    private static readonly XNamespace Qdt = "urn:un:unece:uncefact:data:standard:QualifiedDataType:100";
    private static readonly XNamespace Cbc = InvoiceXml.Cbc;
    private static readonly XNamespace Cac = "urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2";

    /// <summary>Reads CII, UBL or FA(3) XML into an editable model and reports every unmapped element or attribute. Parsing alone does not establish compliance.</summary>
    /// <param name="bytes">Invoice XML; a byte array converts implicitly. The bytes are copied.</param>
    /// <param name="options">Input limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    /// <remarks>
    /// The syntax is detected from the root element. UBL document notes use the EN 16931 syntax binding: a leading #CODE# identifies
    /// BT-21 and the remaining text is BT-22. FA(3) national VAT buckets and P_15 are kept verbatim in <see cref="InvoiceReadResult.Fa3"/>;
    /// no rounding, exchange rate or advance settlement is invented.
    /// </remarks>
    public static InvoiceReadResult Read(ReadOnlyMemory<byte> bytes, InvoiceLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        ReadOwned(InvoiceLoadOptions.Snapshot(options).Capture(bytes), cancellationToken);

    /// <summary>Reads invoice XML from the stream's current position to its end. Consumes at most the input limit plus one byte and leaves the stream open.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Input limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    public static InvoiceReadResult Read(Stream stream, InvoiceLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        ReadOwned(InvoiceLoadOptions.Snapshot(options).Capture(stream, cancellationToken), cancellationToken);

    /// <summary>Reads invoice XML from a file under the same limits.</summary>
    /// <param name="path">Source file path.</param>
    /// <param name="options">Input limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    public static InvoiceReadResult Read(string path, InvoiceLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        ReadOwned(InvoiceLoadOptions.Snapshot(options).Capture(path, cancellationToken), cancellationToken);

    private static InvoiceReadResult ReadOwned(byte[] snapshot, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        XDocument document = InvoiceXml.Parse(snapshot);
        cancellationToken.ThrowIfCancellationRequested();
        XElement root = document.Root ?? throw new InvalidDataException("Invoice XML has no document element.");
        if (root.Name.Namespace == Fa3InvoiceReader.Ns) return Fa3InvoiceReader.Read(root, snapshot);
        InvoiceProfileDeclaration declaration = InvoiceProfileDeclaration.Read(document);
        var context = new InvoiceXmlReadContext();
        context.Consume(root);
        Invoice invoice = declaration.Syntax == InvoiceSyntax.Cii ? ReadCii(root, context, declaration.Profile) : ReadUbl(root, context);
        new InvoiceModelLimits().Check(invoice);
        if (!declaration.Profile.HasValue) context.Loss(root, "The source guideline is not in the supported profile catalogue.");
        return new InvoiceReadResult(invoice, declaration, snapshot, context.Finish(root));
    }

    private static DateTime? CiiDate(InvoiceXmlReadContext c, XElement? parent, string name, bool qualified = false) =>
        c.Date(c.Child(c.Child(parent, Ram + name), (qualified ? Qdt : Udt) + "DateTimeString"), true);
    private static InvoicePeriod? CiiPeriod(InvoiceXmlReadContext c, XElement? parent) {
        XElement? element = c.Child(parent, Ram + "BillingSpecifiedPeriod");
        return element == null ? null : new InvoicePeriod { Start = CiiDate(c, element, "StartDateTime"), End = CiiDate(c, element, "EndDateTime") };
    }
    private static InvoicePeriod? UblPeriod(InvoiceXmlReadContext c, XElement? parent, out string? taxPointCode) {
        XElement? element = c.Child(parent, Cac + "InvoicePeriod");
        taxPointCode = c.Text(element, Cbc + "DescriptionCode");
        if (element == null) return null;
        DateTime? start = c.Date(c.Child(element, Cbc + "StartDate")), end = c.Date(c.Child(element, Cbc + "EndDate"));
        return start == null && end == null ? null : new InvoicePeriod { Start = start, End = end };
    }
    private static byte[]? Binary(InvoiceXmlReadContext c, XElement? element) {
        string? value = c.Value(element);
        if (value == null) return null;
        try {
            byte[] data = OfficeBase64.FromBase64String(value);
            if (data.Length > 8 * 1024 * 1024) throw new InvalidDataException("Supporting document exceeds 8 MiB.");
            return data;
        } catch (FormatException exception) { throw new InvalidDataException("Supporting document contains invalid Base64.", exception); }
    }
    private static void Agree(InvoiceXmlReadContext c, XElement source, string? expected, string? actual, string field) {
        if (expected != actual) c.Loss(source, "Multiple " + field + " values cannot be represented by one model field.");
    }
}
