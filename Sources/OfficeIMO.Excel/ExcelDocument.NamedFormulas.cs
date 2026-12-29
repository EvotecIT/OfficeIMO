using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>Creates or replaces a workbook or worksheet-scoped formula definition.</summary>
        /// <param name="name">The defined name used by worksheet formulas.</param>
        /// <param name="formula">An Excel expression, with or without a leading equals sign.</param>
        /// <param name="scope">The worksheet scope, or null for a workbook name.</param>
        /// <param name="save">Whether to persist the workbook change immediately.</param>
        /// <param name="hidden">Whether Excel hides the name from its normal name list.</param>
        /// <param name="validationMode">How the defined name is validated or sanitized.</param>
        /// <remarks>Storage preserves expressions outside the calculation subset. Calculation reports those expressions as unsupported.
        /// Like Excel, a reference without <c>$</c> is relative to A1 and moves with the cell that uses the name.</remarks>
        public void SetNamedFormula(string name, string formula, ExcelSheet? scope = null, bool save = true,
            bool hidden = false, ExcelDefinedNameValidationMode validationMode = ExcelDefinedNameValidationMode.Sanitize) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);
            ArgumentException.ThrowIfNullOrWhiteSpace(formula);
            string expression = Utilities.ExcelSanitizer.SanitizeFormula(formula, qualifyArrayFunctions: true, document: this,
                definedName: candidate => GetNamedRangeText(candidate, scope));
            if (string.IsNullOrWhiteSpace(expression)) throw new ArgumentException("A formula is required.", nameof(formula));
            if (scope != null) expression = QualifySheetNames(expression, scope.Name, GetSheetPositionIndex(scope));
            StoreDefinedName(NormalizeDefinedName(name, validationMode), expression, scope, save, hidden);
        }

        /// <summary>
        /// Puts the sheet in front of the names that belong to it, as Excel stores them in a formula of a name of that sheet.
        /// Excel gives #NAME? for INDEX(Choices,2):INDEX(Choices,4) and accepts INDEX('Data'!Choices,2):INDEX('Data'!Choices,4).
        /// </summary>
        private string QualifySheetNames(string expression, string sheetName, uint sheetIndex) {
            OfficeXmlNode definedNames = ExcelPartRef.Workbook(this).Root.Child(DefinedNameMarkup, "definedNames");
            if (definedNames.IsNone) return expression;
            return ExcelFormulaSyntaxTree.Parse(expression).RewriteNames(name =>
                name.IndexOf('!') >= 0 || FindReplacedDefinedNames(definedNames, name, sheetIndex).Count == 0
                    ? name : "'" + EscapeSheetName(sheetName) + "'!" + name);
        }

        /// <summary>States the sheet of its names in formulas read from an XLS file, which refers to a name by its position.</summary>
        internal void QualifyImportedSheetNames() {
            OfficeXmlNode definedNames = ExcelPartRef.Workbook(this).Root.Child(DefinedNameMarkup, "definedNames");
            if (definedNames.IsNone) return;
            foreach (OfficeXmlNode definition in definedNames.Children(DefinedNameMarkup, "definedName").ToList()) {
                if (definition.UInt32Attribute("localSheetId") is not uint index
                    || Sheets.FirstOrDefault(sheet => GetSheetPositionIndex(sheet) == index) is not ExcelSheet scope) continue;
                string qualified = QualifySheetNames(definition.InnerText, scope.Name, index);
                if (qualified != definition.InnerText) definition.SetInnerText(qualified);
            }
            InvalidateDefinedNameInputs();
        }
    }
}
