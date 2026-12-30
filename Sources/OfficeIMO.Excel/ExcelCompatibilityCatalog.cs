using OfficeIMO.Drawing;

namespace OfficeIMO.Excel;

/// <summary>Versioned capability contracts for BIFF8 XLS and BIFF12 XLSB interoperability.</summary>
internal static class ExcelCompatibilityCatalog {
    private const string XlsFormatId = "Excel.Xls";
    private const string XlsbFormatId = "Excel.Xlsb";

    /// <summary>Gets the current machine-readable BIFF8 XLS contract.</summary>
    public static OfficeCapabilityCatalog Xls { get; } = new(
        "OfficeIMO.Excel.LegacyXls",
        schemaVersion: 1,
        new[] {
            XlsNative("Lifecycle.File", "Lifecycle", "Path, stream, byte, synchronous, and asynchronous workbook flows."),
            XlsSubset("Lifecycle.Variants", "Lifecycle", "XLS, XLT, XLA, XLM, and XLW legacy extension classification.",
                "All legacy variants are detected and reported. Native output is intentionally limited to XLS until each variant has a proven writer contract."),
            XlsNative("Structure.Worksheets", "Structure", "Worksheets, order, names, visibility, selected tab, and active sheet."),
            XlsSubset("Structure.LegacySheetKinds", "Structure", "Chart, macro, dialog, and other legacy sheet kinds.",
                "Chart sheets project to chart-sheet parts. Macro, dialog, and unsupported sheet kinds remain explicit conversion findings."),
            XlsNative("Cells.Values", "Cells", "Numeric, text, Boolean, error, blank, date, and cached formula values."),
            XlsSubset("Cells.RichText", "Cells", "Cell rich-text runs and phonetic information.",
                "Common rich text is editable; unsupported phonetic and formatting variants are preserved or blocked."),
            XlsSubset("Formulas.Tokens", "Formulas", "BIFF8 formula tokens, shared formulas, arrays, names, and cached results.",
                "A broad tested token subset is native. Unsupported functions, token forms, and multi-cell array cases are diagnosed before output."),
            XlsSubset("Formatting.Styles", "Formatting", "Fonts, number formats, fills, borders, alignment, protection, and XF inheritance.",
                "Common BIFF8 style records are editable; non-representable Open XML styling blocks legacy output."),
            XlsNative("Structure.Geometry", "Structure", "Row and column geometry, hidden state, outlines, merges, panes, views, and selections."),
            XlsNative("Navigation.Hyperlinks", "Navigation", "Internal and external hyperlinks."),
            XlsNative("Review.Comments", "Review", "Classic cell comments and authors."),
            XlsSubset("Data.AutoFilterSort", "Data", "AutoFilter, sort state, and supported filter criteria.",
                "Supported BIFF8 filter forms are native; modern-only filters are preflight-blocked."),
            XlsSubset("Data.Validation", "Data", "Data-validation rules, prompts, and error messages.",
                "Supported rule and formula subsets are native."),
            XlsSubset("Data.ConditionalFormatting", "Data", "Classic conditional-formatting rules and differential formatting.",
                "Classic rules are native; modern extension rules are approximated or blocked."),
            XlsNative("Names.DefinedNames", "Names", "Workbook and worksheet defined names and supported external-sheet references."),
            XlsSubset("Print.PageSetup", "Print", "Page setup, margins, breaks, print titles and areas, and headers and footers.",
                "Supported printer settings and header/footer text are native; unsupported relationships are blocked."),
            XlsNative("Security.Protection", "Security", "Workbook, worksheet, range, sharing, and classic password-hash protection metadata."),
            XlsSubset("Metadata.Properties", "Metadata", "Built-in and custom compound-file document properties.",
                "Supported scalar properties are native; unknown variants remain preservation-owned."),
            XlsVisualFallback("Drawing.ImagesShapes", "Drawing", "Worksheet images, shapes, text boxes, groups, and controls.",
                OfficeCapabilityCoverageState.Native,
                "Supported legacy images project editably. Unsupported modern drawing content either blocks or is rendered into a palette-quantized cell raster; PreservationOnly can also retain the source carrier."),
            XlsVisualFallback("Drawing.Charts", "Drawing", "Embedded charts and chart sheets.",
                OfficeCapabilityCoverageState.Approximated,
                "Chart-sheet structure and supported chart visuals project through the editable model. Unsupported modern chart output either blocks or is rendered into a palette-quantized cell raster."),
            XlsVisualFallback("Analytics.Sparklines", "Analytics", "Modern sparklines and their rendered appearance.",
                OfficeCapabilityCoverageState.Dropped,
                "BIFF8 has no native sparkline model. Visual modes render the complete worksheet into a palette-quantized cell raster; strict modes block."),
            XlsVisualFallback("Analytics.Pivots", "Analytics", "Pivot tables, pivot caches, slicers, and timelines.",
                OfficeCapabilityCoverageState.Dropped,
                "Existing binary metadata is detected or preserved. Unsupported modern output either blocks or uses the omission-gated worksheet cell-raster fallback."),
            XlsOpaque("Embedded.Vba", "Embedded", "VBA project storage and macro-sheet behavior.",
                OfficeCompatibilityImpacts.Behavioral | OfficeCompatibilityImpacts.Security | OfficeCompatibilityImpacts.Carrier),
            XlsOpaque("Embedded.OleActiveX", "Embedded", "OLE packages, ActiveX controls, and cached previews.",
                OfficeCompatibilityImpacts.Behavioral | OfficeCompatibilityImpacts.Security | OfficeCompatibilityImpacts.Carrier),
            XlsOpaque("Security.DigitalSignatures", "Security", "Legacy digital-signature streams and storages.",
                OfficeCompatibilityImpacts.Security | OfficeCompatibilityImpacts.Carrier),
            new OfficeCapability(
                "Excel.Security.Encryption", XlsFormatId, OfficeDocumentFamily.Excel, "Security",
                "BIFF8 XOR, classic RC4, and RC4 CryptoAPI password-to-open encryption.",
                OfficeCapabilityRepresentability.Native,
                OfficeCapabilityCoverageState.Native, OfficeCapabilityCoverageState.Native,
                OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.Native,
                OfficeCapabilityCoverageState.Dropped,
                OfficeCompatibilityImpacts.Security | OfficeCompatibilityImpacts.Carrier,
                "XOR, classic RC4 and supported CryptoAPI input can be loaded with a password. Classic BIFF8 RC4/MD5 output includes retained pivot-cache and revision streams; VBA and format-exempt metadata stay unencrypted. Cross-generation conversion reports removal of password protection and blocks by default."),
            XlsOpaque("Preservation.UnknownRecords", "Preservation", "Unknown BIFF records, compound streams, and storages.",
                OfficeCompatibilityImpacts.Semantic | OfficeCompatibilityImpacts.Carrier | OfficeCompatibilityImpacts.Editability),
            SourceCarrier(XlsFormatId, "Excel.Xls.Preservation.SourceCarrier")
        });

    /// <summary>Gets the current machine-readable BIFF12 XLSB contract.</summary>
    public static OfficeCapabilityCatalog Xlsb { get; } = new(
        "OfficeIMO.Excel.Xlsb",
        schemaVersion: 1,
        new[] {
            XlsbNative("Lifecycle.File", "Lifecycle", "Path, stream, byte, new-package, exact-copy, and preservation-aware rewrite flows."),
            XlsbNative("Structure.Worksheets", "Structure", "Worksheet order, names, visibility, workbook views, and date system."),
            XlsbNative("Cells.Values", "Cells", "Numeric, text, rich text, Boolean, error, blank, date, shared-string, and cached formula values."),
            XlsbSubset("Formulas.Tokens", "Formulas", "BIFF12 formulas, cached values, and supported defined-name tokens.",
                "Scalar, shared, array and dynamic-array formulas are written with the functions, whole rows and columns, structured references, other-sheet and multi-sheet references, links to other workbooks, defined names, LET and LAMBDA they use. A LAMBDA called where it is written, a trimmed range and an undefined name block; unchanged unsupported payloads in a loaded XLSB remain native."),
            XlsbSubset("Formatting.Styles", "Formatting", "Fonts, number formats, fills, borders, alignment, protection, and cell formats.",
                "Cell formats, gradients, named cell styles, differential formats, custom table styles and workbook colors project and are written natively. Style extensions such as slicer styles, and borders with inner lines, block."),
            XlsbSubset("Formatting.Conditional", "Formatting", "Conditional formatting rules, color scales, data bars, and icon sets.",
                "Cell-value, expression, text, date, top/bottom, average, duplicate, blank and error rules, color scales, data bars and icon sets project and are written natively; edited rules are re-encoded on rewrite. Excel 2010 rules, with their data bar axes, custom icon sets and references to other sheets, are written natively too; a text rule that looks for the text of a cell becomes the same formula rule."),
            XlsbNative("Structure.Geometry", "Structure", "Dimensions, rows, columns, merges, panes, views, selections, and outline metadata."),
            XlsbNative("Navigation.Hyperlinks", "Navigation", "Internal and relationship-backed external hyperlinks.", editableRoundTrip: true),
            XlsbSubset("Data.AutoFilter", "Data", "Worksheet AutoFilter ranges, their criteria, and sort orders.",
                "Every filter criterion, including colors, and sort orders by value, color, icon or custom list are written natively. Filters can be added, edited, resized and removed in a loaded XLSB; a loaded filter whose criteria the model cannot show can only be kept or removed."),
            XlsbSubset("Data.Validation", "Data", "Worksheet data validation rules, messages, and ranges.",
                "List, whole-number, decimal, date, time, text-length and custom rules project and are written natively; edited rules are re-encoded on rewrite. Rules read from Excel 2010 records are written back to them, and an ordinary rule uses one when its formula requires it. A typed list of 256 to 4,095 characters is stored the way Excel stores it and stays one list. A list source can be a range or a function that returns one, on any sheet. A rule that cannot be read stays unchanged while blocking other edits of the sheet's rules."),
            XlsbSubset("Data.Tables", "Data", "Tables, their columns, totals, styles, AutoFilters, and structured references.",
                "Tables and structured references project and are written natively, and edits to existing tables are rewritten in place. Custom table styles, sort orders and alternative text are kept; formatting set for a header cell through the table is not written while the header row is shown. Tables, and the columns of a table, can be added to and removed from a loaded XLSB. Query tables, and removing a column that a slicer or a formula that could not be read uses, block."),
            XlsbSubset("Review.Comments", "Review", "Notes with their VML drawing, and threaded comments with their authors.",
                "Notes and threaded comments project and are written natively, and can be added, edited and removed in a loaded XLSB. Adding notes to a loaded sheet whose VML drawing holds other objects blocks."),
            XlsbNative("Print.PageSetup", "Print", "Print options, margins, page setup, printer settings, and headers and footers with their pictures."),
            XlsbNative("Print.PageBreaks", "Print", "Manual row and column page breaks."),
            XlsbNative("Cells.IgnoredErrors", "Cells", "Ignored error-check ranges."),
            XlsbSubset("Cells.RichValues", "Cells", "Pictures in cells, linked data types, and errors such as #SPILL!.",
                "Rich values project with their parts and are written natively. Pictures in cells can be added, replaced and removed in a loaded XLSB, except when its cells also hold cube values or its rich values can't be read. Other metadata of cell values, such as cube values, blocks."),
            XlsbNative("Security.Protection", "Security", "Workbook and worksheet classic protection metadata."),
            XlsbNative("Names.DefinedNames", "Names", "Supported workbook defined names and self-sheet references."),
            XlsbNative("Calculation.Settings", "Calculation", "Workbook calculation mode, iteration, and related supported properties."),
            XlsbNative("Metadata.Properties", "Metadata", "Core, extended, and custom document properties.", editableRoundTrip: true),
            XlsbSubset("Drawing.ImagesShapes", "Drawing", "Images, shapes, controls, and drawing relationships.",
                "Worksheet drawings project into the editable model, and their DrawingML drawing, image, and shape parts are written natively, including drawings added, edited or removed in a loaded XLSB. SmartArt is kept with all its parts. New controls still block or use the palette-quantized cell-raster fallback."),
            XlsbSubset("Drawing.Charts", "Drawing", "Charts and chart-sheet relationships.",
                "Charts on worksheets and chart sheets project and are written natively with their styles and colors, including charts and chart sheets added, edited or removed in a loaded XLSB, and follow a sheet rename. ChartEx charts such as waterfall, funnel, treemap and map keep their parts. Custom views and background pictures of a chart sheet block when they are new and stay unchanged in a loaded XLSB."),
            XlsbSubset("Analytics.Pivots", "Analytics", "Pivot tables and their caches.",
                "Pivot tables on worksheet data project and are written natively with their cached records, grouping, filters and styles. OLAP and external sources, consolidated ranges, calculated fields and items, and conditional formatting attached to a pivot block; in a loaded XLSB they stay unchanged."),
            XlsbSubset("Analytics.Sparklines", "Analytics", "Sparkline groups, their colors, markers, and axes.",
                "Sparklines project and are written natively, and can be added, edited and removed in a loaded XLSB. The format stores every color, so a color the group leaves out is written as black."),
            XlsbSubset("Data.ExternalLinks", "Data", "Links to other workbooks, DDE topics, and OLE objects, with their cached values.",
                "Links with their cached sheets, names and values project and are written natively, together with the formulas that use them. Removing or reordering the sheets and names of a link in a loaded XLSB blocks."),
            XlsbVisualFallback("Analytics.SlicersTimelines", "Analytics", "Slicers, timelines, and their caches.",
                "Slicers and timelines in a loaded XLSB stay unchanged. Writing them from another format either blocks or uses the omission-gated worksheet cell-raster fallback."),
            Capability(XlsbFormatId, "Excel.Xlsb.Embedded.Vba", "Embedded", "VBA project and related macro carrier parts.",
                OfficeCapabilityRepresentability.Opaque, OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.PreservedOpaque,
                OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.PreservedOpaque,
                OfficeCompatibilityImpacts.Behavioral | OfficeCompatibilityImpacts.Security | OfficeCompatibilityImpacts.Carrier,
                "The VBA project and its signatures are copied unchanged between macro-enabled XLSX and XLSB; macros are never run. Saving as plain .xlsx needs the macros removed first."),
            XlsbOpaque("Embedded.OleActiveX", "Embedded", "OLE packages, ActiveX controls, and relationship-backed embedded content.",
                OfficeCompatibilityImpacts.Behavioral | OfficeCompatibilityImpacts.Security | OfficeCompatibilityImpacts.Carrier),
            XlsbOpaque("Security.DigitalSignatures", "Security", "Open Packaging Conventions digital signatures.",
                OfficeCompatibilityImpacts.Security | OfficeCompatibilityImpacts.Carrier),
            XlsbOpaque("Preservation.UnknownRecords", "Preservation", "Unknown BIFF12 records and package parts.",
                OfficeCompatibilityImpacts.Semantic | OfficeCompatibilityImpacts.Carrier | OfficeCompatibilityImpacts.Editability),
            SourceCarrier(XlsbFormatId, "Excel.Xlsb.Preservation.SourceCarrier")
        });

    /// <summary>Gets both Excel binary-format contracts in stable order.</summary>
    public static IReadOnlyList<OfficeCapabilityCatalog> All { get; } = Array.AsReadOnly(new[] { Xls, Xlsb });

    private static OfficeCapability XlsNative(string id, string category, string description) => Capability(
        XlsFormatId, "Excel.Xls." + id, category, description, OfficeCapabilityRepresentability.Native,
        OfficeCapabilityCoverageState.Native, OfficeCapabilityCoverageState.Native,
        OfficeCapabilityCoverageState.Native, OfficeCapabilityCoverageState.Native,
        OfficeCapabilityCoverageState.Native);

    private static OfficeCapability XlsSubset(string id, string category, string description, string note) => Capability(
        XlsFormatId, "Excel.Xls." + id, category, description, OfficeCapabilityRepresentability.Native,
        OfficeCapabilityCoverageState.Native, OfficeCapabilityCoverageState.Approximated,
        OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.Approximated,
        OfficeCapabilityCoverageState.Native,
        OfficeCompatibilityImpacts.Visual | OfficeCompatibilityImpacts.Editability, note);

    private static OfficeCapability XlsVisualFallback(
        string id,
        string category,
        string description,
        OfficeCapabilityCoverageState legacyToModern,
        string note) => Capability(
        XlsFormatId, "Excel.Xls." + id, category, description, OfficeCapabilityRepresentability.Approximation,
        OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.Blocked,
        OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.Rasterized,
        legacyToModern,
        OfficeCompatibilityImpacts.Visual | OfficeCompatibilityImpacts.Editability | OfficeCompatibilityImpacts.Carrier, note);

    private static OfficeCapability XlsOpaque(string id, string category, string description, OfficeCompatibilityImpacts impact) => Capability(
        XlsFormatId, "Excel.Xls." + id, category, description, OfficeCapabilityRepresentability.Opaque,
        OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.Blocked,
        OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.Blocked,
        OfficeCapabilityCoverageState.Dropped, impact,
        "Exact carrier retention is safe for unchanged or explicitly preservation-aware XLS flows; editable cross-format parity is not claimed.");

    private static OfficeCapability XlsbNative(string id, string category, string description, bool editableRoundTrip = false) => Capability(
        XlsbFormatId, "Excel.Xlsb." + id, category, description, OfficeCapabilityRepresentability.Native,
        OfficeCapabilityCoverageState.Native, OfficeCapabilityCoverageState.Native,
        editableRoundTrip ? OfficeCapabilityCoverageState.Native : OfficeCapabilityCoverageState.PreservedOpaque,
        OfficeCapabilityCoverageState.Native,
        OfficeCapabilityCoverageState.Native);

    private static OfficeCapability XlsbSubset(string id, string category, string description, string note) => Capability(
        XlsbFormatId, "Excel.Xlsb." + id, category, description, OfficeCapabilityRepresentability.Native,
        OfficeCapabilityCoverageState.Native, OfficeCapabilityCoverageState.Approximated,
        OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.Approximated,
        OfficeCapabilityCoverageState.Native,
        OfficeCompatibilityImpacts.Editability | OfficeCompatibilityImpacts.Carrier, note);

    private static OfficeCapability XlsbVisualFallback(string id, string category, string description, string note) => Capability(
        XlsbFormatId, "Excel.Xlsb." + id, category, description, OfficeCapabilityRepresentability.Approximation,
        OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.Blocked,
        OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.Rasterized,
        OfficeCapabilityCoverageState.EmbeddedSource,
        OfficeCompatibilityImpacts.Visual | OfficeCompatibilityImpacts.Editability | OfficeCompatibilityImpacts.Carrier, note);

    private static OfficeCapability XlsbOpaque(string id, string category, string description, OfficeCompatibilityImpacts impact) => Capability(
        XlsbFormatId, "Excel.Xlsb." + id, category, description, OfficeCapabilityRepresentability.Opaque,
        OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.Blocked,
        OfficeCapabilityCoverageState.PreservedOpaque, OfficeCapabilityCoverageState.Blocked,
        OfficeCapabilityCoverageState.Dropped, impact,
        "Exact package copy and preservation-aware rewrites retain the carrier; conversion never treats unprojected BIFF12 records as editable parity.");

    private static OfficeCapability SourceCarrier(string formatId, string id) => Capability(
        formatId,
        id,
        "Preservation",
        "Hash-verified original source retained beside an editable projection or visual compatibility fallback.",
        OfficeCapabilityRepresentability.Opaque,
        OfficeCapabilityCoverageState.PreservedOpaque,
        OfficeCapabilityCoverageState.NotApplicable,
        OfficeCapabilityCoverageState.PreservedOpaque,
        OfficeCapabilityCoverageState.EmbeddedSource,
        OfficeCapabilityCoverageState.EmbeddedSource,
        OfficeCompatibilityImpacts.Carrier | OfficeCompatibilityImpacts.Editability | OfficeCompatibilityImpacts.Security,
        "Embedding is explicit because original bytes may contain macros, hidden sheets, or embedded payloads. PreservationOnly enables it automatically; callers can recover the verified payload through TryGetCompatibilitySourcePayload.");

    private static OfficeCapability Capability(
        string formatId,
        string id,
        string category,
        string description,
        OfficeCapabilityRepresentability representability,
        OfficeCapabilityCoverageState legacyImport,
        OfficeCapabilityCoverageState newLegacyWrite,
        OfficeCapabilityCoverageState legacyRoundTrip,
        OfficeCapabilityCoverageState modernToLegacy,
        OfficeCapabilityCoverageState legacyToModern,
        OfficeCompatibilityImpacts impact = OfficeCompatibilityImpacts.None,
        string? note = null) => new(
        id, formatId, OfficeDocumentFamily.Excel, category, description, representability,
        legacyImport, newLegacyWrite, legacyRoundTrip, modernToLegacy, legacyToModern, impact, note);
}
