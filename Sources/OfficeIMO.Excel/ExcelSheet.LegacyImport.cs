using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    /// <summary>Retains native custom height zero and explicit visibility independently of worksheet defaults.</summary>
    internal void SetImportedRowGeometry(int rowIndex, double? customHeight, bool hidden) {
        if (rowIndex <= 0) return;
        WriteLockConditional(() => {
            ExcelGridRow row = GetOrCreateRowElement(GetOrCreateSheetData(), rowIndex);
            if (customHeight.HasValue) {
                if (customHeight.Value == 0d) {
                    row.Height = 0d;
                    row.CustomHeight = true;
                } else {
                    SetRowHeightCore(row, customHeight.Value, roundToHundredths: false);
                }
                UpdateSheetFormat(customHeightSet: row.CustomHeight == true);
            }
            row.Hidden = hidden;
        });
    }

    /// <summary>Materializes bounded legacy column ranges once, retaining widths, visibility, outlines and styles.</summary>
    internal void SetImportedColumnLayouts(IReadOnlyList<LegacyXlsColumnLayout> source, Func<ushort, uint?> resolveStyle) {
        if (source.Count == 0) return;
        WriteLockConditional(() => {
            var definitions = new LegacyXlsColumnLayout?[256];
            foreach (LegacyXlsColumnLayout column in source) {
                if (column.StartColumn < 1 || column.EndColumn > definitions.Length || column.StartColumn > column.EndColumn) {
                    throw new InvalidDataException("Invalid imported legacy column range.");
                }
                for (int index = column.StartColumn - 1; index < column.EndColumn; index++) definitions[index] = column;
            }
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            OfficeXmlNode columns = worksheet.Child(spreadsheet, "cols");
            if (columns.IsNone) columns = InsertWorksheetElement(worksheet, "cols");
            foreach (OfficeXmlNode previous in columns.Children(spreadsheet, "col").ToList()) previous.Remove();
            for (int first = 0; first < definitions.Length; first++) {
                LegacyXlsColumnLayout? definition = definitions[first];
                if (definition == null) continue;
                int last = first;
                while (last + 1 < definitions.Length && SameLayout(definition, definitions[last + 1])) last++;
                OfficeXmlNode column = AppendColumn(columns, NewColumn(columns, (uint)first + 1U, (uint)last + 1U));
                column.SetBooleanAttribute("hidden", definition.Hidden);
                column.SetUInt32Attribute("outlineLevel", definition.OutlineLevel);
                column.SetBooleanAttribute("collapsed", definition.Collapsed);
                if (definition.Width > 0) {
                    column.SetDoubleAttribute("width", NormalizeColumnWidth(definition.Width));
                    column.SetBooleanAttribute("customWidth", true);
                }
                uint? style = definition.StyleIndex.HasValue ? resolveStyle(definition.StyleIndex.Value) : null;
                if (style.HasValue) column.SetUInt32Attribute("style", style.Value);
                first = last;
            }
        });

        static bool SameLayout(LegacyXlsColumnLayout left, LegacyXlsColumnLayout? right) =>
            right != null && left.Width == right.Width && left.Hidden == right.Hidden
            && left.OutlineLevel == right.OutlineLevel && left.Collapsed == right.Collapsed && left.StyleIndex == right.StyleIndex;
    }

    /// <summary>Retains the source font zero used by native column-width units.</summary>
    internal void SetImportedDefaultFont(LegacyXlsWorkbook source) {
        if (source.Fonts.Count == 0) return;
        _excelDocument.EditWorkbookStyles(styles => styles.SetLegacyDefaultFont(source));
    }

    /// <summary>Imports inert formula text and its original typed cache without evaluating the expression.</summary>
    internal void SetImportedFormula(int row, int column, string formula, object? cachedValue, bool isError) {
        WriteLockConditional(() => {
            CellFormulaCore(row, column, formula);
            ExcelGridCell cell = GetCell(row, column);
            ExcelWorksheetScan.RemoveInlineString(cell);
            if (cachedValue == null) return;
            FormulaArgumentValue cached = isError ? FormulaArgumentValue.Error((string)cachedValue!)
                : cachedValue is bool boolean ? FormulaArgumentValue.Boolean(boolean)
                : cachedValue is double number ? new FormulaArgumentValue(number, null)
                : new FormulaArgumentValue(null, cachedValue as string ?? string.Empty, sourceCellKind: ExcelCellDataKind.Text);
            SetFormulaCachedValue(WrapFormulaCell(cell), cached, recalculated: false);
            MarkCalculated(WrapFormulaCell(cell), sharedDefinitions: null);
        });
    }
}
