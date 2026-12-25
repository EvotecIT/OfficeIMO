using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Compares a loaded worksheet's feature elements with the ones decoded from its source records. Unchanged collections
    /// keep their native records; changed ones are re-encoded with the same writers new workbooks use.
    /// </summary>
    internal static class XlsbWorksheetFeatureRewritePlan {
        internal static IReadOnlyList<XlsbRecordBlockEdit> Create(XlsbWorksheetFeatureContext context, XlsbSheet source) {
            ArgumentNullException.ThrowIfNull(context);
            ArgumentNullException.ThrowIfNull(source);
            OfficeXmlNode worksheet = context.WorksheetMarkup;
            var edits = new List<XlsbRecordBlockEdit>();
            // A collection the save leaves out keeps its source records, so the file stays as it was for that feature.
            void Edit(string code, Func<IEnumerable<XlsbRecordBlockEdit>> create) {
                XlsbRecordBlockEdit[] created = Array.Empty<XlsbRecordBlockEdit>();
                if (XlsbWriteLoss.TryWrite(code, context.Sheet, () => created = create().ToArray())) edits.AddRange(created);
            }
            OfficeXmlNode sourceExtensions = source.FeatureElements.FirstOrDefault(static element =>
                element.Is(Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, "extLst"));
            // Ordinary and Excel 2010 rules share their priorities, so they change together.
            if (!XlsbWorksheetFeatureProjector.Matches(worksheet, source, "conditionalFormatting")
                || !XlsbFutureRecord.Matches(worksheet, sourceExtensions, XlsbExtendedConditionalFormattingWriter.ElementName)) {
                Edit(XlsbWriteLoss.Codes.ConditionalFormatting, () => {
                    if (source.HasUnprojectedConditionalFormatting) {
                        throw new NotSupportedException(
                            $"Native XLSB rewriting cannot change conditional formatting on worksheet '{context.Sheet.Name}' because it also holds conditional formatting that is kept as native records. Save as .xlsx to retain that change.");
                    }
                    var links = new HashSet<Guid>();
                    IReadOnlyList<XlsbGeneratedRecord> extended = XlsbExtendedConditionalFormattingWriter.Create(context, links);
                    return new[] {
                        new XlsbRecordBlockEdit(XlsbWorksheetConditionalFormattingWriter.BrtBeginConditionalFormatting,
                            XlsbWorksheetConditionalFormattingWriter.BrtEndConditionalFormatting, XlsbWorksheetConditionalFormattingWriter.Create(context, links)),
                        new XlsbRecordBlockEdit(XlsbExtendedConditionalFormattingWriter.BrtBeginConditionalFormattings, XlsbFutureRecord.BrtFRTEnd, extended)
                    };
                });
            }
            if (!XlsbFutureRecord.Matches(worksheet, sourceExtensions, XlsbSparklineCodec.ElementName)) {
                Edit(XlsbWriteLoss.Codes.Sparkline, () => {
                    if (source.HasUnprojectedSparklines) {
                        throw new NotSupportedException($"Native XLSB rewriting cannot change the sparklines of worksheet '{context.Sheet.Name}' because some of them are kept as native records.");
                    }
                    return new[] { new XlsbRecordBlockEdit(XlsbSparklineCodec.BrtBeginSparklineGroups, XlsbFutureRecord.BrtFRTEnd, XlsbSparklineCodec.Create(context)) };
                });
            }
            if (!XlsbWorksheetFeatureProjector.Matches(worksheet, source, XlsbPhoneticSettingsCodec.ElementName)) {
                Edit(XlsbWriteLoss.Codes.Layout, () => new[] { new XlsbRecordBlockEdit(XlsbPhoneticSettingsCodec.BrtPhoneticInfo,
                    XlsbPhoneticSettingsCodec.BrtPhoneticInfo, XlsbPhoneticSettingsCodec.CreateRecords(worksheet, context.Sheet.Name)) });
            }
            OfficeXmlNode sort = XlsbSortStateCodec.Find(worksheet);
            OfficeXmlNode sourceSort = source.AutoFilter?.SortState is { Exists: true } filtered ? filtered
                : source.FeatureElements.FirstOrDefault(static element => element.Is(Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, XlsbSortStateCodec.ElementName));
            if (sort.Exists != sourceSort.Exists || sort.Exists && !XlsbProjectionXmlComparer.SameContent(sort, sourceSort)) {
                Edit(XlsbWriteLoss.Codes.SortState, () => {
                    if (source.HasUnprojectedSortState) {
                        throw new NotSupportedException($"Native XLSB rewriting cannot change the sort order of worksheet '{context.Sheet.Name}' because it holds a condition that is kept as a native record.");
                    }
                    return new[] { new XlsbRecordBlockEdit(XlsbSortStateCodec.BrtBeginSortState, XlsbSortStateCodec.BrtEndSortState,
                        XlsbSortStateCodec.CreateRecords(sort, context.Sheet)) };
                });
            }
            if (!XlsbWorksheetFeatureProjector.Matches(worksheet, source, "rowBreaks")
                || !XlsbWorksheetFeatureProjector.Matches(worksheet, source, "colBreaks")) {
                Edit(XlsbWriteLoss.Codes.PageBreak, () => new[] {
                    new XlsbRecordBlockEdit(XlsbWorksheetPageBreakWriter.BrtBeginRwBrk, XlsbWorksheetPageBreakWriter.BrtEndRwBrk,
                        XlsbWorksheetPageBreakWriter.CreateRowBreaks(context)),
                    new XlsbRecordBlockEdit(XlsbWorksheetPageBreakWriter.BrtBeginColBrk, XlsbWorksheetPageBreakWriter.BrtEndColBrk,
                        XlsbWorksheetPageBreakWriter.CreateColumnBreaks(context))
                });
            }
            if (!XlsbWorksheetFeatureProjector.Matches(worksheet, source, "ignoredErrors")) {
                Edit(XlsbWriteLoss.Codes.IgnoredError, () => new[] { new XlsbRecordBlockEdit(XlsbWorksheetIgnoredErrorWriter.BrtBeginCellIgnoreECs,
                    XlsbWorksheetIgnoredErrorWriter.BrtEndCellIgnoreECs, XlsbWorksheetIgnoredErrorWriter.Create(context)) });
            }
            if (!XlsbWorksheetFeatureProjector.Matches(worksheet, source, "dataValidations")) {
                Edit(XlsbWriteLoss.Codes.DataValidation, () => {
                    if (source.HasUndecodedDataValidations) {
                        throw new NotSupportedException($"Native XLSB rewrite cannot change the data validations of worksheet '{context.Sheet.Name}' because some of its existing validations could not be decoded.");
                    }
                    if (source.HasExtendedDataValidations) {
                        throw new NotSupportedException($"Native XLSB rewrite cannot change the data validations of worksheet '{context.Sheet.Name}' because it also holds Office 2010 validations that are kept as native records.");
                    }
                    return new[] { new XlsbRecordBlockEdit(XlsbWorksheetDataValidationWriter.BrtBeginDVals,
                        XlsbWorksheetDataValidationWriter.BrtEndDVals, XlsbWorksheetDataValidationWriter.Create(context)) };
                });
            }
            return edits;
        }
    }
}
