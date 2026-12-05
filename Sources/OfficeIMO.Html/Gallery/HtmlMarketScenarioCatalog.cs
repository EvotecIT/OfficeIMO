namespace OfficeIMO.Html;

/// <summary>
/// Curated scenario catalog for market-facing OfficeIMO HTML examples.
/// </summary>
internal static class HtmlMarketScenarioCatalog {
    private static readonly IReadOnlyList<HtmlMarketScenario> Scenarios = new List<HtmlMarketScenario> {
        new HtmlMarketScenario("invoice", "Invoice", HtmlConversionProfile.Document, new[] { "tables", "currency", "branding", "round-trip" }, "Convert billing HTML into editable DOCX and PDF-ready output."),
        new HtmlMarketScenario("account-statement", "Account Statement", HtmlConversionProfile.HighFidelityPrint, new[] { "paged-media", "tables", "running-content", "extraction" }, "Render transaction statements with stable page and text evidence."),
        new HtmlMarketScenario("quarterly-report", "Quarterly Report", HtmlConversionProfile.Document, new[] { "headings", "tables", "forms", "diagnostics" }, "Turn generated operational reports into validated office documents."),
        new HtmlMarketScenario("business-letter", "Business Letter", HtmlConversionProfile.Document, new[] { "headings", "addresses", "links", "print-layout" }, "Create clean correspondence for image, PDF, and editable-document workflows."),
        new HtmlMarketScenario("certificate", "Certificate", HtmlConversionProfile.HighFidelityPrint, new[] { "borders", "gradients", "typography", "print-layout" }, "Produce a fixed-page visual document without rasterizing the PDF page."),
        new HtmlMarketScenario("product-catalog", "Product Catalog", HtmlConversionProfile.HighFidelityPrint, new[] { "grid", "cards", "links", "print-layout" }, "Render catalog cards once for image and searchable PDF output."),
        new HtmlMarketScenario("legal-contract", "Legal Contract", HtmlConversionProfile.Semantic, new[] { "headings", "numbered-lists", "comments", "links" }, "Preserve contract structure for editing, review, and audit trails."),
        new HtmlMarketScenario("email-render", "Email Render", HtmlConversionProfile.Semantic, new[] { "inline-styles", "images", "links", "resource-policy" }, "Ingest email-like HTML safely while reporting blocked resources."),
        new HtmlMarketScenario("dashboard-print", "Dashboard Print", HtmlConversionProfile.HighFidelityPrint, new[] { "cards", "charts", "computed-style", "print-layout" }, "Create a visual-first review artifact from dashboard HTML."),
        new HtmlMarketScenario("multilingual-bidi", "Multilingual BiDi", HtmlConversionProfile.Document, new[] { "language", "direction", "tables", "fonts" }, "Validate right-to-left and mixed-language document conversion."),
        new HtmlMarketScenario("static-standards-showcase", "Static Standards Showcase", HtmlConversionProfile.HighFidelityPrint, new[] { "running-elements", "row-subgrid", "clip-path", "pdf-tags", "bookmarks" }, "Exercise the strict managed page, layout, vector-effect, navigation, and tagged-PDF contracts in one artifact."),
        new HtmlMarketScenario("book-extract", "Book Extract", HtmlConversionProfile.HighFidelityPrint, new[] { "long-form", "columns", "footnotes", "named-pages", "running-content" }, "Render long-form chapters and an appendix through explicit paged-document rules."),
        new HtmlMarketScenario("application-form", "Application Form", HtmlConversionProfile.Document, new[] { "forms", "controls", "grid", "links", "pdf-fields" }, "Turn a dedicated business form into a visual artifact and an interactive searchable PDF."),
        new HtmlMarketScenario("chart-report", "Chart Report", HtmlConversionProfile.HighFidelityPrint, new[] { "svg", "gradients", "filters", "clip-path", "tables" }, "Keep static data graphics and their semantic labels in screen and document outputs."),
        new HtmlMarketScenario("browser-local-workbench", "Browser-local Workbench", HtmlConversionProfile.HighFidelityPrint, new[] { "application-shell", "grid", "flex", "sticky", "dark-theme" }, "Capture a browser-local application shell through explicit screen, print, and screen-to-page intents.")
    }.AsReadOnly();

    /// <summary>Gets all curated market scenarios.</summary>
    public static IReadOnlyList<HtmlMarketScenario> All => Scenarios;

    /// <summary>Gets a scenario by id.</summary>
    public static HtmlMarketScenario Get(string id) {
        foreach (HtmlMarketScenario scenario in Scenarios) {
            if (string.Equals(scenario.Id, id, StringComparison.OrdinalIgnoreCase)) {
                return scenario;
            }
        }

        throw new ArgumentException("Unknown HTML market scenario '" + id + "'.", nameof(id));
    }
}
