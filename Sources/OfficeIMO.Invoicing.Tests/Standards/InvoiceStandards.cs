namespace OfficeIMO.Invoicing.Validation.Tests;

public sealed class InvoiceStandardsTheoryAttribute : TheoryAttribute {
    public InvoiceStandardsTheoryAttribute() {
        if (Environment.GetEnvironmentVariable("OFFICEIMO_INVOICE_STANDARDS_TESTS") != "1") Skip = "Opt-in authority artifact validation; run Build/Test-InvoicingStandards.ps1.";
    }
}

/// <summary>The pinned rules and engine. Each group of standards tests is a class of its own, so that they run side by side.</summary>
internal static class InvoiceStandards {
    internal static InvoiceRuleBundle Bundle() => InvoiceRuleBundle.Load(
        Environment.GetEnvironmentVariable("OFFICEIMO_INVOICE_RULE_BUNDLE") ?? throw new InvalidOperationException("Rule bundle path is required."),
        Environment.GetEnvironmentVariable("OFFICEIMO_INVOICE_PEPPOL_RULES"),
        Environment.GetEnvironmentVariable("OFFICEIMO_INVOICE_FACTURX_RULE_BUNDLE"));
    internal static SaxonInvoiceRulesRunner Runner() => new SaxonInvoiceRulesRunner(
        Environment.GetEnvironmentVariable("OFFICEIMO_INVOICE_SAXON_JAR") ?? throw new InvalidOperationException("Saxon path is required."),
        Environment.GetEnvironmentVariable("OFFICEIMO_INVOICE_JAVA") ?? "java");
    internal static string Report(InvoiceValidationReport report) => report.SchemaStatus + "/" + report.BusinessRulesStatus + "\n" + string.Join("\n", report.Diagnostics.Select(d => d.Code + ": " + d.Message));
}
