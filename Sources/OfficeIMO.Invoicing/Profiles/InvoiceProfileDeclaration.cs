using System.Xml.Linq;
using Shared = OfficeIMO.Internal.Invoicing;

namespace OfficeIMO.Invoicing;

/// <summary>The namespace-aware invoice declaration. Identification does not establish schema or business-rule validation.</summary>
public sealed class InvoiceProfileDeclaration {
    /// <summary>The form code FA(3) documents declare in <c>KodFormularza/@kodSystemowy</c>.</summary>
    internal const string Fa3FormCode = "FA (3)";

    private InvoiceProfileDeclaration(InvoiceSyntax syntax, string guidelineId, InvoiceProfile? profile) {
        Syntax = syntax;
        GuidelineId = guidelineId;
        Profile = profile;
    }

    /// <summary>Identified XML syntax.</summary>
    public InvoiceSyntax Syntax { get; }
    /// <summary>Exact trimmed guideline/customization identifier. FA(3) documents report their form code, <c>FA (3)</c>.</summary>
    public string GuidelineId { get; }
    /// <summary>Recognized EN profile, or null for an unsupported identifier and for FA(3).</summary>
    public InvoiceProfile? Profile { get; }

    /// <summary>Reads one unambiguous declaration from CII, UBL or FA(3) XML, rejecting malformed, oversized, DTD-bearing, and ambiguous XML.</summary>
    /// <param name="bytes">Invoice XML; a byte array converts implicitly.</param>
    /// <param name="options">Input limits, or null for the defaults.</param>
    public static InvoiceProfileDeclaration Read(ReadOnlyMemory<byte> bytes, InvoiceLoadOptions? options = null) =>
        Read(InvoiceXml.Parse(InvoiceLoadOptions.Snapshot(options).Capture(bytes)));

    internal static InvoiceProfileDeclaration Read(XDocument document) {
        if (document.Root?.Name == Fa3InvoiceReader.Ns + "Faktura") return Fa3;
        var declaration = Shared.InvoiceProfileDeclaration.Read(document);
        return new InvoiceProfileDeclaration((InvoiceSyntax)declaration.Syntax, declaration.GuidelineId,
            declaration.Profile.HasValue ? (InvoiceProfile)declaration.Profile.Value : null);
    }

    internal static InvoiceProfileDeclaration Fa3 { get; } = new(InvoiceSyntax.Fa3, Fa3FormCode, null);
}
