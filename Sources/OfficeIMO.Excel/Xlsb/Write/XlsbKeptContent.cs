using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>
/// The tables, conditional formats, validations and sparklines of a loaded workbook that stay as they were although they were
/// edited, because the edit can't be written. The names and tables that their formulas use have to stay too.
/// </summary>
internal sealed class XlsbKeptContent {
    private readonly Dictionary<(string Sheet, string Code), string> _reasons = new();

    internal bool IsEmpty => _reasons.Count == 0;

    /// <param name="sheetName">The worksheet.</param>
    /// <param name="code">The kind of content, one of <see cref="XlsbWriteLoss.Codes"/>.</param>
    internal bool Contains(string sheetName, string code) => _reasons.ContainsKey((sheetName, code));

    /// <summary>Refuses to replace content that stays, which other formulas already count on.</summary>
    internal void EnsureReplaced(ExcelSheet sheet, string code) {
        if (_reasons.TryGetValue((sheet.Name, code), out string? reason)) throw new NotSupportedException(reason);
    }

    /// <summary>
    /// Finds the edits that a collecting save leaves out. Names and formulas are encoded afterwards, against the content that
    /// the file really gets.
    /// </summary>
    /// <param name="document">The workbook being saved.</param>
    /// <param name="source">The workbook as it was loaded.</param>
    /// <param name="removesNames">Whether a loaded name is missing from the document.</param>
    internal static XlsbKeptContent Find(ExcelDocument document, XlsbWorkbook source, bool removesNames) {
        var kept = new XlsbKeptContent();
        if (!XlsbWriteLoss.Collecting) return kept;
        bool hasTables = source.Sheets.Any(static sheet => sheet.Tables.Count != 0 || sheet.HasUnreadableTables)
            || document.Sheets.Any(static sheet => ExcelPartRef.Worksheet(sheet).PartsOfKind(ExcelPartKind.Table).Any());
        if (!hasTables && !removesNames) return kept;
        // The save itself reports the loss.
        using ExcelBinaryWriteLoss probe = ExcelBinaryWriteLoss.BeginProbe(document, xlsb: true);
        while (true) {
            var structure = new XlsbSheetStructure(document, source, kept);
            var formulas = new XlsbFormulaWriteContext(document, source, structure);
            structure.Names.Encode(formulas, structure.BindNames);
            // Content that stays can need names and tables that were free to go before.
            var found = new List<KeyValuePair<(string, string), string>>();
            void Check(ExcelSheet sheet, string code, Func<string?> refusal) {
                if (!kept.Contains(sheet.Name, code) && refusal() is { } reason) found.Add(new KeyValuePair<(string, string), string>((sheet.Name, code), reason));
            }
            foreach (ExcelSheet sheet in document.Sheets) {
                XlsbSheet? loaded = formulas.SourceSheet(sheet);
                if (hasTables) Check(sheet, XlsbWriteLoss.Codes.Table, () => XlsbWorksheetPartsRewrite.FindTableRefusal(document, sheet, loaded, source, formulas));
                if (loaded == null) continue;
                foreach (string code in XlsbWorksheetFeatureRewritePlan.FormulaFeatures) {
                    Check(sheet, code, () => XlsbWorksheetFeatureRewritePlan.FindRefusal(new XlsbWorksheetFeatureContext(document, sheet, formulas, parts: null) {
                        ExtensionFormats = new XlsbExtensionFormats(source.Stylesheet == null ? OfficeXmlNode.None : ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(document)),
                            source.Stylesheet?.PartialDifferentialFormats)
                    }, loaded, code));
                }
            }
            if (found.Count == 0) return kept;
            foreach (KeyValuePair<(string, string), string> item in found) kept._reasons.Add(item.Key, item.Value);
        }
    }
}
