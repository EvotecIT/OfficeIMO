using OfficeIMO.Excel.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Xml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {

        private static class ExtendedWorkbookPackageWriter {
            internal static void Write(Stream destination, ExtendedWorkbookPackageModel model, CancellationToken ct, ExcelExecutionPolicy? execution = null, OfficeTheme? defaultFontTheme = null) {
                Stopwatch? stageWatch = execution?.OnTiming == null ? null : Stopwatch.StartNew();
                void ReportTiming(string operation) {
                    if (stageWatch == null || execution == null) {
                        return;
                    }

                    execution.ReportTiming(operation, stageWatch.Elapsed);
                    stageWatch.Restart();
                }

                using ExcelPackageArchive archive = ExcelPackageArchive.Create(destination);
                DirectDataSetWorkbookWriter.ExtendedDirectWritePlan? directWritePlan = null;
                bool useMixedDirectWorksheetEntries = CanUseMixedDirectWorksheetEntries(model);
                if ((useMixedDirectWorksheetEntries || CanUseDirectWorksheetEntries(model))
                    && DirectDataSetWorkbookWriter.TryCreateExtendedWritePlan(
                        model.DirectDataSetModel!,
                        ct,
                        out var candidateDirectWritePlan,
                        disableSharedStrings: useMixedDirectWorksheetEntries)) {
                    directWritePlan = candidateDirectWritePlan;
                }
                ReportTiming("Save.ExtendedPackage.CreateDirectWritePlan");

                WriteExtendedContentTypesEntry(archive, model.Parts, directWritePlan != null, directWritePlan?.HasSharedStrings == true);
                WriteExtendedRelationshipsEntry(archive, "_rels/.rels", model.PackageRelationships);
                WriteTextEntry(archive, "docProps/core.xml", model.CorePropertiesXml);
                WriteTextEntry(archive, "docProps/app.xml", model.AppPropertiesXml);
                ReportTiming("Save.ExtendedPackage.WriteFixedEntries");

                bool keepsWorkbookStyles = model.DirectDataSetModel?.WorkbookStyles != null;
                string? directStylesXml = directWritePlan == null || keepsWorkbookStyles
                    ? null
                    : DirectDataSetWorkbookWriter.CreateExtendedStylesXml(directWritePlan.StylePlan, GetWorkbookStylesheet(model), defaultFontTheme)
                        ?? throw new InvalidOperationException("Workbook styles conflict with the direct worksheet styles.");
                bool wroteDirectStyles = false;
                bool wroteDirectSharedStrings = false;
#if NET8_0_OR_GREATER
                using PreparedDirectWorksheets? preparedWorksheets = PreparedDirectWorksheets.TryCreate(archive, model, directWritePlan, execution, ct);
#endif
                foreach (var part in model.Parts) {
                    ct.ThrowIfCancellationRequested();
                    if (directStylesXml != null && part.Part is WorkbookStylesPart) {
                        DirectDataSetWorkbookWriter.WriteExtendedStyles(archive, directStylesXml);
                        wroteDirectStyles = true;
                        ReportTiming("Save.ExtendedPackage.WriteDirectStyles");
                    } else if (directWritePlan?.HasSharedStrings == true && part.Part is SharedStringTablePart) {
                        DirectDataSetWorkbookWriter.WriteExtendedSharedStrings(archive, directWritePlan);
                        wroteDirectSharedStrings = true;
                        ReportTiming("Save.ExtendedPackage.WriteDirectSharedStrings");
                    } else if (directWritePlan != null
                        && part.Part is WorksheetPart directWorksheetPart
                        && model.DirectWorksheetModels.TryGetValue(directWorksheetPart, out DirectDataSetSheetModel? directSheetModel)) {
                        string? tableRelationshipId = null;
                        if (directSheetModel.HasTable) {
                            var tablePart = directWorksheetPart.TableDefinitionParts.FirstOrDefault();
                            if (tablePart != null) {
                                tableRelationshipId = directWorksheetPart.GetIdOfPart(tablePart);
                            }
                        }

#if NET8_0_OR_GREATER
                        if (preparedWorksheets?.TryWrite(directWorksheetPart, part.Path) != true)
#endif
                        DirectDataSetWorkbookWriter.WriteExtendedWorksheet(archive, directWritePlan, directSheetModel, part.Path, tableRelationshipId, ct,
                            allowBackgroundCompression: execution?.AllowsBackgroundProcessing == true);
                        ReportTiming("Save.ExtendedPackage.WriteDirectWorksheet");
                    } else if (part.Stylesheet is { } stylesheet) {
                        WriteRawPartEntry(archive, part.Path, stylesheet.Write());
                        ReportTiming("Save.ExtendedPackage.WriteStylesheet");
                    } else if (part.PivotRoot is { } pivotRoot) {
                        using Stream pivotStream = archive.OpenEntry(part.Path, CompressionLevel.Fastest);
                        pivotRoot.Write(pivotStream);
                    } else if (part.CopyRawPart) {
                        WriteRawPartEntry(archive, part.Path, part.Part);
                        ReportTiming("Save.ExtendedPackage.WriteRawPart");
                    } else if (part.Part is WorksheetPart worksheetPart
                        && ExcelSheet.TryGetLoadedGrid(ExcelPartRef.FromSdk(worksheetPart), out ExcelWorksheetGrid grid)) {
                        if (!CanWriteSimpleWorksheet(worksheetPart, worksheetPart.Worksheet!, grid, out _, allowDrawings: true, allowPivotTables: true)) {
                            using Stream worksheetOutput = archive.OpenEntry(part.Path, CompressionLevel.Fastest);
                            ExcelSheet.WriteWorksheet(grid, worksheetOutput);
                        } else {
                            var tablePartIds = worksheetPart.TableDefinitionParts
                                .Select(worksheetPart.GetIdOfPart)
                                .ToDictionary(static id => id, static id => string.Empty, StringComparer.Ordinal);
                            var hyperlinkRelationships = worksheetPart.HyperlinkRelationships
                                .Select(static relationship => new FastHyperlinkRelationshipModel(
                                    relationship.Id,
                                    relationship.Uri.OriginalString,
                                    relationship.IsExternal))
                                .ToList();
                            var worksheetModel = new FastWorksheetPackageModel(
                                string.Empty,
                                0U,
                                null,
                                string.Empty,
                                part.Path,
                                GetRelationshipsPath(part.Path),
                                worksheetPart.Worksheet!,
                                grid,
                                tablePartIds,
                                hyperlinkRelationships);
                            WriteWorksheetEntry(archive, worksheetModel);
                            ReportTiming("Save.ExtendedPackage.WriteSimpleWorksheet");
                        }
                    } else {
                        WriteOpenXmlElementEntry(archive, part.Path, part.RootElement!,
                            preserveLineEndings: part.Part is SharedStringTablePart || part.Part is WorksheetPart);
                        ReportTiming("Save.ExtendedPackage.WriteOpenXmlPart");
                    }

                    var relationships = CreateRelationships(part.Part, part.Path, model.PartMap, directWritePlan);
                    if (relationships.Count != 0) {
                        WriteExtendedRelationshipsEntry(archive, GetRelationshipsPath(part.Path), relationships);
                        ReportTiming("Save.ExtendedPackage.WriteRelationships");
                    }
                }

                if (directStylesXml != null && !wroteDirectStyles) {
                    DirectDataSetWorkbookWriter.WriteExtendedStyles(archive, directStylesXml);
                    ReportTiming("Save.ExtendedPackage.WriteDirectStyles");
                }

                if (directWritePlan?.HasSharedStrings == true && !wroteDirectSharedStrings) {
                    DirectDataSetWorkbookWriter.WriteExtendedSharedStrings(archive, directWritePlan);
                    ReportTiming("Save.ExtendedPackage.WriteDirectSharedStrings");
                }
            }

            internal static OfficeXmlNode GetWorkbookStylesheet(ExtendedWorkbookPackageModel model) {
                foreach (var part in model.Parts) {
                    if (part.Stylesheet is { } stylesheet) return stylesheet.Root;
                }

                return default;
            }

            /// <summary>Whether the direct worksheet styles can carry the workbook's differential and custom number formats.</summary>
            internal static bool CanWriteDirectStyles(ExtendedWorkbookPackageModel model, OfficeTheme? defaultFontTheme) {
                return model.DirectDataSetModel == null
                    || model.DirectDataSetModel.WorkbookStyles != null
                    || DirectDataSetWorkbookWriter.CreateExtendedStylesXml(
                        DirectDataSetWorkbookWriter.DirectStylePlan.Create(model.DirectDataSetModel), GetWorkbookStylesheet(model), defaultFontTheme) != null;
            }

            /// <summary>
            /// Whether every sheet of the direct-save model is written from that model, with its table part, so rows that
            /// are only in the model reach the package without first being written into the worksheets.
            /// </summary>
            internal static bool WritesEveryDirectWorksheet(ExtendedWorkbookPackageModel model) =>
                (CanUseMixedDirectWorksheetEntries(model) || CanUseDirectWorksheetEntries(model))
                && model.DirectWorksheetModels.All(pair => !pair.Value.HasTable
                    || (pair.Key as WorksheetPart)?.TableDefinitionParts.Any() == true);

            private static bool CanUseDirectWorksheetEntries(ExtendedWorkbookPackageModel model) {
                if (model.DirectDataSetModel == null
                    || model.DirectDataSetModel.Sheets.Count == 0
                    || model.DirectWorksheetModels.Count != model.DirectDataSetModel.Sheets.Count) {
                    return false;
                }

                int worksheetPartCount = 0;
                foreach (var part in model.Parts) {
                    if (part.Part is WorksheetPart) {
                        worksheetPartCount++;
                    }
                }

                if (model.DirectWorksheetModels.Count != worksheetPartCount
                    && !CanUseMixedDirectWorksheetEntries(model)) {
                    return false;
                }

                foreach (var pair in model.DirectWorksheetModels) {
                    if (pair.Key is not WorksheetPart worksheetPart) {
                        return false;
                    }

                    DirectDataSetSheetModel sheetModel = pair.Value;
                    if (!sheetModel.HasTable) {
                        continue;
                    }

                    var tablePart = worksheetPart.TableDefinitionParts.FirstOrDefault();
                    if (tablePart == null) {
                        return false;
                    }
                }

                return true;
            }

            private static IReadOnlyList<ExtendedRelationshipModel> CreateRelationships(
                OpenXmlPartContainer container,
                string sourcePath,
                IReadOnlyDictionary<OpenXmlPart, ExtendedPartModel> partMap,
                DirectDataSetWorkbookWriter.ExtendedDirectWritePlan? directWritePlan) {
                var relationships = new List<ExtendedRelationshipModel>();
                foreach (var child in container.Parts) {
                    if (!partMap.TryGetValue(child.OpenXmlPart, out var targetPart)) {
                        continue;
                    }

                    relationships.Add(new ExtendedRelationshipModel(
                        child.RelationshipId,
                        child.OpenXmlPart.RelationshipType,
                        GetRelativeTargetPath(sourcePath, targetPart.Path),
                        isExternal: false));
                }

                foreach (var hyperlink in container.HyperlinkRelationships) {
                    relationships.Add(new ExtendedRelationshipModel(
                        hyperlink.Id,
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                        hyperlink.Uri.OriginalString,
                        hyperlink.IsExternal));
                }

                foreach (var external in container.ExternalRelationships) {
                    relationships.Add(new ExtendedRelationshipModel(
                        external.Id,
                        external.RelationshipType,
                        external.Uri.OriginalString,
                        isExternal: true));
                }

                if (directWritePlan != null
                    && container is WorkbookPart
                    && !relationships.Any(static relationship => string.Equals(
                        relationship.RelationshipType,
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
                        StringComparison.Ordinal))) {
                    relationships.Add(new ExtendedRelationshipModel(
                        CreateRelationshipId(relationships),
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
                        "styles.xml",
                        isExternal: false));
                }

                if (directWritePlan?.HasSharedStrings == true
                    && container is WorkbookPart
                    && !relationships.Any(static relationship => string.Equals(
                        relationship.RelationshipType,
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
                        StringComparison.Ordinal))) {
                    relationships.Add(new ExtendedRelationshipModel(
                        CreateRelationshipId(relationships),
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
                        "sharedStrings.xml",
                        isExternal: false));
                }

                return relationships;
            }

            private static string CreateRelationshipId(IReadOnlyList<ExtendedRelationshipModel> relationships) {
                for (int i = 1; ; i++) {
                    string id = "rId" + InvariantNumberText.Get(i);
                    if (!relationships.Any(relationship => string.Equals(relationship.Id, id, StringComparison.Ordinal))) {
                        return id;
                    }
                }
            }
        }

    }
}
