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
            foreach (string code in FormulaFeatures) {
                if (IsChanged(worksheet, source, code)) {
                    Edit(code, () => {
                        (context.Formulas as XlsbFormulaWriteContext)?.Kept.EnsureReplaced(context.Sheet, code);
                        return CreateFormulaFeature(context, source, code);
                    });
                }
            }
            if (!XlsbWorksheetFeatureProjector.Matches(worksheet, source, XlsbProtectedRangeCodec.ElementName)) {
                Edit(XlsbWriteLoss.Codes.AllowedEditRange, () => {
                    if (source.HasUnprojectedProtectedRanges)
                        throw new NotSupportedException($"Native XLSB rewriting cannot change the allowed edit ranges of worksheet '{context.Sheet.Name}' because one of them could not be read. Save as .xlsx.");
                    // A salted hash comes in front of its range, so the ranges are written together.
                    return new[] {
                        new XlsbRecordBlockEdit(XlsbProtectedRangeCodec.BrtRangeProtectionIso, XlsbProtectedRangeCodec.BrtRangeProtectionIso,
                            XlsbProtectedRangeCodec.CreateRecords(worksheet, context.Sheet.Name)),
                        new XlsbRecordBlockEdit(XlsbProtectedRangeCodec.BrtRangeProtection, XlsbProtectedRangeCodec.BrtRangeProtection, Array.Empty<XlsbGeneratedRecord>())
                    };
                });
            }
            foreach (var (element, begin, end, code, description) in XlsbWorksheetAnalysisCodec.Collections) {
                if (XlsbWorksheetFeatureProjector.Matches(worksheet, source, element)) continue;
                Edit(code, () => {
                    if (source.UnreadAnalysis.Contains(element))
                        throw new NotSupportedException($"Native XLSB rewriting cannot change worksheet '{context.Sheet.Name}' where it holds {description} that could not be read. Save as .xlsx to retain that change.");
                    return new[] { new XlsbRecordBlockEdit(begin, end, XlsbWorksheetAnalysisCodec.CreateRecords(worksheet, element)) };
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
            return edits;
        }

        /// <summary>The features whose records hold formulas, by the code of their loss.</summary>
        internal static readonly string[] FormulaFeatures = {
            XlsbWriteLoss.Codes.ConditionalFormatting, XlsbWriteLoss.Codes.Sparkline, XlsbWriteLoss.Codes.DataValidation
        };

        /// <summary>The feature that a formula record belongs to; for one in a future-record block, the record that opens the block's collection.</summary>
        internal static string? FeatureOf(int recordType) => recordType switch {
            XlsbWorksheetConditionalFormattingWriter.BrtBeginCFRule or XlsbWorksheetConditionalFormattingWriter.BrtCFVO
                or XlsbExtendedConditionalFormattingWriter.BrtBeginConditionalFormattings => XlsbWriteLoss.Codes.ConditionalFormatting,
            XlsbSparklineCodec.BrtBeginSparklineGroups => XlsbWriteLoss.Codes.Sparkline,
            XlsbWorksheetDataValidationWriter.BrtDVal or XlsbWorksheetDataValidationWriter.BrtBeginDVals14 => XlsbWriteLoss.Codes.DataValidation,
            _ => null
        };

        /// <summary>Whether the worksheet's collection of a feature differs from the loaded one, so that the save writes it anew.</summary>
        internal static bool IsChanged(OfficeXmlNode worksheet, XlsbSheet source, string feature) {
            OfficeXmlNode sourceExtensions = source.FeatureElements.FirstOrDefault(static element =>
                element.Is(Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, "extLst"));
            return feature switch {
                // Ordinary and Excel 2010 rules share their priorities, so they change together.
                XlsbWriteLoss.Codes.ConditionalFormatting => !XlsbWorksheetFeatureProjector.Matches(worksheet, source, "conditionalFormatting")
                    || !XlsbFutureRecord.Matches(worksheet, sourceExtensions, XlsbExtendedConditionalFormattingWriter.ElementName),
                XlsbWriteLoss.Codes.Sparkline => !XlsbFutureRecord.Matches(worksheet, sourceExtensions, XlsbSparklineCodec.ElementName),
                _ => !XlsbWorksheetFeatureProjector.Matches(worksheet, source, XlsbWorksheetDataValidationWriter.ElementName)
                    || !XlsbFutureRecord.Matches(worksheet, sourceExtensions, XlsbWorksheetDataValidationWriter.ElementName)
            };
        }

        /// <summary>Why the edits of a feature can't be written, or null when they can or there are none.</summary>
        internal static string? FindRefusal(XlsbWorksheetFeatureContext context, XlsbSheet source, string feature) {
            if (!IsChanged(context.WorksheetMarkup, source, feature)) return null;
            try {
                CreateFormulaFeature(context, source, feature);
                return null;
            } catch (NotSupportedException exception) {
                return exception.Message;
            }
        }

        private static XlsbRecordBlockEdit[] CreateFormulaFeature(XlsbWorksheetFeatureContext context, XlsbSheet source, string feature) {
            switch (feature) {
                case XlsbWriteLoss.Codes.ConditionalFormatting:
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
                case XlsbWriteLoss.Codes.Sparkline:
                    if (source.HasUnprojectedSparklines) {
                        throw new NotSupportedException($"Native XLSB rewriting cannot change the sparklines of worksheet '{context.Sheet.Name}' because some of them are kept as native records.");
                    }
                    return new[] { new XlsbRecordBlockEdit(XlsbSparklineCodec.BrtBeginSparklineGroups, XlsbFutureRecord.BrtFRTEnd, XlsbSparklineCodec.Create(context)) };
                default:
                    if (source.HasUndecodedDataValidations) {
                        throw new NotSupportedException($"Native XLSB rewrite cannot change the data validations of worksheet '{context.Sheet.Name}' because some of its existing validations could not be decoded.");
                    }
                    var (ordinary, extendedValidations) = XlsbWorksheetDataValidationWriter.Create(context);
                    return new[] {
                        new XlsbRecordBlockEdit(XlsbWorksheetDataValidationWriter.BrtBeginDVals, XlsbWorksheetDataValidationWriter.BrtEndDVals, ordinary),
                        new XlsbRecordBlockEdit(XlsbWorksheetDataValidationWriter.BrtBeginDVals14, XlsbFutureRecord.BrtFRTEnd, extendedValidations)
                    };
            }
        }
    }
}
