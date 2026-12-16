namespace OfficeIMO.Invoicing.Tests;

internal static class InvoiceTestContracts {
    internal static InvoiceXmlOptions En16931(InvoiceSyntax syntax = InvoiceSyntax.Cii) =>
        new() { Release = InvoiceSpecificationRelease.En16931_1_3_16, Syntax = syntax, Profile = InvoiceProfile.En16931 };

    internal static InvoiceXmlOptions XRechnung(InvoiceSyntax syntax) =>
        new() { Release = InvoiceSpecificationRelease.XRechnung_3_0_2_2026_08_31, Syntax = syntax, Profile = InvoiceProfile.XRechnung };

    internal static InvoiceXmlOptions Peppol() =>
        new() { Release = InvoiceSpecificationRelease.PeppolBis_3_0_21, Syntax = InvoiceSyntax.Ubl, Profile = InvoiceProfile.PeppolBis };

    internal static InvoiceXmlOptions FacturX(InvoiceProfile profile, OfficeLossPolicy policy = OfficeLossPolicy.Fail) =>
        new() { Release = InvoiceSpecificationRelease.FacturX_1_09_2_Zugferd_2_5_2, Syntax = InvoiceSyntax.Cii, Profile = profile, LossPolicy = policy };

    internal static InvoiceXmlOptions For(InvoiceSyntax syntax, InvoiceProfile profile) => profile switch {
        InvoiceProfile.En16931 => En16931(syntax),
        InvoiceProfile.XRechnung => XRechnung(syntax),
        InvoiceProfile.PeppolBis when syntax == InvoiceSyntax.Ubl => Peppol(),
        _ => FacturX(profile)
    };

    /// <summary>Rewrites a parsed model only when it represents all observed source data.</summary>
    internal static byte[] Rewrite(InvoiceReadResult read, InvoiceXmlOptions options) {
        if (!read.HasCompleteMapping) throw new InvalidDataException("Rewriting would discard unmapped source data.");
        return InvoiceSerializer.ToBytes(read.Invoice, options);
    }
}
