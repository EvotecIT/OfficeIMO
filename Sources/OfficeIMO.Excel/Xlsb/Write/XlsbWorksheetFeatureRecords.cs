using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>What a worksheet feature writer can use while it encodes one generated worksheet.</summary>
    internal sealed class XlsbWorksheetFeatureContext {
        internal XlsbWorksheetFeatureContext(
            ExcelDocument document,
            ExcelSheet sheet,
            IXlsbFormulaEncodingContext? formulas,
            XlsbWorksheetPackageParts? parts,
            XlsbRichTextFontTable? richText = null) {
            Document = document ?? throw new ArgumentNullException(nameof(document));
            Sheet = sheet ?? throw new ArgumentNullException(nameof(sheet));
            Formulas = formulas;
            Parts = parts;
            RichText = richText;
        }

        /// <summary>The pivot caches of the save, which its pivot tables refer to.</summary>
        internal XlsbPivotCacheTable? PivotCaches { get; init; }

        /// <summary>The slicers and timelines of the save.</summary>
        internal XlsbFilterControlTable? FilterControls { get; init; }

        /// <summary>The formats of Excel 2010 rules; null where the save writes no style table.</summary>
        internal XlsbExtensionFormats? ExtensionFormats { get; init; }

        internal ExcelDocument Document { get; }

        internal ExcelSheet Sheet { get; }

        internal OfficeXmlNode WorksheetMarkup => XlsbWorksheetMarkup.Root(Sheet);

        /// <summary>Encodes formula text against the workbook's sheets and names; null where formulas cannot be encoded.</summary>
        internal IXlsbFormulaEncodingContext? Formulas { get; }

        /// <summary>Collects related parts and worksheet relationships; null where the writer cannot add parts.</summary>
        internal XlsbWorksheetPackageParts? Parts { get; }

        /// <summary>Maps formatted text runs to BrtFont indexes, adding fonts where needed; null where fonts cannot be added.</summary>
        internal XlsbRichTextFontTable? RichText { get; }

        /// <summary>
        /// Encodes <paramref name="formulaText"/> and returns the shared cce/rgce/cb/rgcb layout of CellParsedFormula
        /// without the leading grbitFlags, the layout DVParsedFormula, CFParsedFormula and similar structures use.
        /// </summary>
        /// <remarks>resultClass is the operand class of the result (ExcelNativeFormulaOperandTypes); value class by default.</remarks>
        internal byte[] EncodeFormula(string formulaText, string purpose, byte resultClass = ExcelNativeFormulaOperandTypes.Value) {
            if (Formulas == null) {
                throw new NotSupportedException($"Native XLSB generation cannot encode the {purpose} formula on worksheet '{Sheet.Name}'.");
            }
            string text = formulaText.StartsWith("=", StringComparison.Ordinal) ? formulaText.Substring(1) : formulaText;
            if (!Formulas.TryEncode(text, Sheet.Name, out byte[] payload, out string? reason, resultClass: resultClass)) {
                throw new NotSupportedException($"Native XLSB generation cannot encode the {purpose} formula '{formulaText}' on worksheet '{Sheet.Name}': {reason}");
            }
            if (payload.Length < 2) throw new InvalidDataException("The native formula encoder returned a truncated payload.");
            var result = new byte[payload.Length - 2];
            Buffer.BlockCopy(payload, 2, result, 0, result.Length);
            return result;
        }
    }

    /// <summary>
    /// Generated BIFF12 records for worksheet content written after the cell table, grouped by their position in the
    /// MS-XLSB WORKSHEET grammar (section 2.1.7.62). <see cref="XlsbWorksheetPartWriter"/> writes each group in place.
    /// </summary>
    internal sealed class XlsbWorksheetFeatureRecords {
        internal static readonly XlsbWorksheetFeatureRecords Empty = new XlsbWorksheetFeatureRecords();

        /// <summary>*CONDITIONALFORMATTING, after MERGECELLS and BrtPhoneticInfo.</summary>
        internal List<XlsbGeneratedRecord> ConditionalFormatting { get; } = new List<XlsbGeneratedRecord>();

        /// <summary>[DVALS], before the hyperlinks.</summary>
        internal List<XlsbGeneratedRecord> DataValidations { get; } = new List<XlsbGeneratedRecord>();

        /// <summary>[RWBRK] [COLBRK], after HEADERFOOTER.</summary>
        internal List<XlsbGeneratedRecord> PageBreaks { get; } = new List<XlsbGeneratedRecord>();

        /// <summary>[IGNOREECS], after CELLWATCHES.</summary>
        internal List<XlsbGeneratedRecord> IgnoredErrors { get; } = new List<XlsbGeneratedRecord>();

        /// <summary>[BrtDrawing] [BrtLegacyDrawing] [BrtLegacyDrawingHF], after SMARTTAGS.</summary>
        internal List<XlsbGeneratedRecord> Drawings { get; } = new List<XlsbGeneratedRecord>();

        /// <summary>[LISTPARTS], after WEBPUBITEMS.</summary>
        internal List<XlsbGeneratedRecord> TableParts { get; } = new List<XlsbGeneratedRecord>();

        /// <summary>FRTWORKSHEET future records, immediately before BrtEndSheet.</summary>
        internal List<XlsbGeneratedRecord> FutureRecords { get; } = new List<XlsbGeneratedRecord>();

        /// <summary>The relationship BrtPageSetup names for the printer's own settings, or null.</summary>
        internal string? PrinterSettingsRelationshipId { get; set; }

        internal static XlsbWorksheetFeatureRecords Create(XlsbWorksheetFeatureContext context) {
            ArgumentNullException.ThrowIfNull(context);
            var records = new XlsbWorksheetFeatureRecords();
            records.Append(XlsbWriteLoss.Codes.ConditionalFormatting, context, XlsbWorksheetConditionalFormattingWriter.Append);
            records.Append(XlsbWriteLoss.Codes.PageBreak, context, XlsbWorksheetPageBreakWriter.Append);
            records.Append(XlsbWriteLoss.Codes.IgnoredError, context, XlsbWorksheetIgnoredErrorWriter.Append);
            records.Append(XlsbWriteLoss.Codes.DataValidation, context, XlsbWorksheetDataValidationWriter.Append);
            records.Append(XlsbWriteLoss.Codes.WorksheetPart, context, XlsbWorksheetPrinterSettings.Append);
            // BrtDrawing precedes the comments' BrtLegacyDrawing in the WORKSHEET grammar.
            records.Append(XlsbWriteLoss.Codes.Drawing, context, XlsbWorksheetDrawingWriter.Append);
            records.Append(XlsbWriteLoss.Codes.Comment, context, XlsbWorksheetCommentWriter.Append);
            records.Append(XlsbWriteLoss.Codes.ThreadedComment, context, XlsbThreadedCommentParts.Append);
            records.Append(XlsbWriteLoss.Codes.Drawing, context, XlsbWorksheetHeaderPictures.Append);
            records.Append(XlsbWriteLoss.Codes.Table, context, XlsbWorksheetTableWriter.Append);
            records.Append(XlsbWriteLoss.Codes.PivotTable, context, XlsbPivotCacheTable.Append);
            // Follows the Excel 2010 conditional formatting in the FRTWORKSHEET grammar.
            records.Append(XlsbWriteLoss.Codes.Sparkline, context, XlsbSparklineCodec.Append);
            records.Append(XlsbWriteLoss.Codes.Slicer, context, XlsbFilterControlTable.Append);
            return records;
        }

        /// <summary>Runs one feature writer; a feature the save leaves out keeps none of its records, parts or relationships.</summary>
        private void Append(string code, XlsbWorksheetFeatureContext context, Action<XlsbWorksheetFeatureRecords, XlsbWorksheetFeatureContext> append) {
            List<XlsbGeneratedRecord>[] groups = { ConditionalFormatting, DataValidations, PageBreaks, IgnoredErrors, Drawings, TableParts, FutureRecords };
            int[] counts = groups.Select(static group => group.Count).ToArray();
            XlsbWorksheetPackageParts.Snapshot? parts = context.Parts?.Mark();
            if (XlsbWriteLoss.TryWrite(code, context.Sheet, () => append(this, context))) return;
            for (int index = 0; index < groups.Length; index++) {
                groups[index].RemoveRange(counts[index], groups[index].Count - counts[index]);
            }
            if (parts.HasValue) context.Parts!.Restore(parts.Value);
        }
    }
}
