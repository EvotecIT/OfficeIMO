using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Carries a loaded worksheet's legacy comments through a native rewrite. Unchanged comment and VML parts are copied;
    /// edited ones are re-encoded into the same package parts, so the worksheet record, relationships and content types
    /// stay valid. <see cref="XlsbWorksheetPartsRewrite"/> adds the first note of a worksheet and removes the last one.
    /// </summary>
    internal static class XlsbWorksheetCommentRewrite {
        /// <summary>
        /// Writes the edited comments, or, when a save that collects loss meets a change it can't encode, keeps the source
        /// comments and records the loss.
        /// </summary>
        internal static void Apply(ExcelDocument document, ExcelSheet sheet, XlsbSheet source, XlsbWorkbook sourceWorkbook,
            XlsbRichTextFontTable? fonts, IDictionary<string, byte[]> replacements) {
            var staged = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            if (!XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Comment, sheet, () => Stage(document, sheet, source, sourceWorkbook, fonts, staged))) return;
            foreach (KeyValuePair<string, byte[]> part in staged) replacements[part.Key] = part.Value;
        }

        private static void Stage(ExcelDocument document, ExcelSheet sheet, XlsbSheet source, XlsbWorkbook sourceWorkbook,
            XlsbRichTextFontTable? fonts, IDictionary<string, byte[]> replacements) {
            XlsbComments? native = source.Comments;
            if (native == null || !ExcelPartRef.Worksheet(sheet).FirstPartOfKind(ExcelPartKind.WorksheetComments).Exists
                || XlsbWorksheetCommentModel.Read(sheet, "Native XLSB rewriting") is not { } model) return;

            XlsbProjectionPreservationGuard guard = document.NativeXlsbPreservation;
            bool commentsChanged = !guard.MatchesCaptured(model.CommentsPart);
            bool vmlChanged = model.VmlPart.IsNone ? native.VmlPartName != null : !guard.MatchesCaptured(model.VmlPart);
            if (!commentsChanged && !vmlChanged) return;
            if (model.VmlPart.IsNone || native.VmlPartName == null) {
                throw new NotSupportedException($"Native XLSB rewriting cannot add or remove the drawing that displays the comments on worksheet '{sheet.Name}'; save as .xlsx to retain that change.");
            }

            if (commentsChanged) {
                if (fonts == null) {
                    throw new NotSupportedException($"Native XLSB rewriting cannot encode the comments on worksheet '{sheet.Name}' without a style table.");
                }
                byte[] part = XlsbWorksheetCommentWriter.CreatePart(model.Comments, fonts, native, sourceWorkbook.Stylesheet, sheet.Name);
                replacements[native.PartName] = part;
            }
            if (vmlChanged) {
                // The part keeps its relationships, such as the picture of a control beside the notes, while nothing behind them changed.
                IReadOnlyDictionary<string, Package.XlsbPackageRelationship> loaded = sourceWorkbook.RelatedParts[native.VmlPartName].Relationships;
                if (model.VmlPart.Package!.Relationships(model.VmlPart.Name).Any(relationship => !loaded.ContainsKey(relationship.Id))
                    || model.VmlPart.Parts.Any(pair => !guard.MatchesCapturedGraph(pair.Part))) {
                    throw new NotSupportedException($"Native XLSB rewriting cannot change a comment drawing with related parts on worksheet '{sheet.Name}'.");
                }
                replacements[native.VmlPartName] = model.ReadVml();
            }
        }
    }
}
