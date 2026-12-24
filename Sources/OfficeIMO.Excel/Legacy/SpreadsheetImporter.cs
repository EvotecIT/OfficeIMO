using System.Collections.ObjectModel;
using System.Globalization;
using OfficeIMO.Excel;
using OfficeIMO.Legacy;

namespace OfficeIMO.Excel.Legacy;

// Reads Lotus 1-2-3, Quattro Pro, Multiplan, Microsoft Works, SYLK and DIF spreadsheets without executing macros or
// resolving external links. ExcelDocument.Load routes these sources here; readers and tests use the richer result.
internal static class SpreadsheetImporter {
    private static readonly ILegacySpreadsheetAdapter[] Adapters = {
        new SylkAdapter(),
        new DifAdapter(),
        new QuattroProAdapter(),
        new MicrosoftWorksSpreadsheetAdapter(),
        new MultiplanAdapter(),
        new Lotus123Adapter()
    };

    internal static SpreadsheetDetection Detect(string path, SpreadsheetImportOptions? options = null, CancellationToken cancellationToken = default) {
        SpreadsheetImportOptions effective = Prepare(options, path);
        return Detect(OfficeLegacyImportBuffer.ReadAll(path, effective.Limits, cancellationToken), effective, cancellationToken);
    }

    internal static SpreadsheetDetection Detect(Stream stream, SpreadsheetImportOptions? options = null, CancellationToken cancellationToken = default) {
        SpreadsheetImportOptions effective = Prepare(options, options?.SourceName);
        return Detect(OfficeLegacyImportBuffer.ReadAll(stream, effective.Limits, cancellationToken), effective, cancellationToken);
    }

    internal static SpreadsheetDetection Detect(byte[] data, SpreadsheetImportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(data);
        SpreadsheetImportOptions effective = Prepare(options, options?.SourceName);
        if (data.Length > effective.Limits.MaxInputBytes) throw new OfficeLimitExceededException("legacy-import", "MaxInputBytes", effective.Limits.MaxInputBytes, message: "Legacy spreadsheet input exceeds the configured byte limit.");
        cancellationToken.ThrowIfCancellationRequested();
        return SelectAdapter(data, effective, cancellationToken).Detection;
    }

    internal static SpreadsheetImportResult Import(string path, SpreadsheetImportOptions? options = null, CancellationToken cancellationToken = default) {
        SpreadsheetImportOptions effective = Prepare(options, path);
        return Import(OfficeLegacyImportBuffer.ReadAll(path, effective.Limits, cancellationToken), effective, cancellationToken);
    }

    internal static SpreadsheetImportResult Import(Stream stream, SpreadsheetImportOptions? options = null, CancellationToken cancellationToken = default) {
        SpreadsheetImportOptions effective = Prepare(options, options?.SourceName);
        return Import(OfficeLegacyImportBuffer.ReadAll(stream, effective.Limits, cancellationToken), effective, cancellationToken);
    }

    internal static SpreadsheetImportResult Import(byte[] data, SpreadsheetImportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(data);
        SpreadsheetImportOptions effective = Prepare(options, options?.SourceName);
        if (data.Length > effective.Limits.MaxInputBytes) throw new OfficeLimitExceededException("legacy-import", "MaxInputBytes", effective.Limits.MaxInputBytes, message: "Legacy spreadsheet input exceeds the configured byte limit.");
        (ILegacySpreadsheetAdapter adapter, SpreadsheetDetection detection) = SelectAdapter(data, effective, cancellationToken);
        LegacySpreadsheetModel model = adapter.Parse(data, effective, cancellationToken);
        if (effective.RequireStructured && model.Quality != LegacyImportQuality.Structured) {
            throw new InvalidDataException($"The {detection.ProfileId} adapter produced salvage quality while structured import was required.");
        }

        PrepareNameProjection(model, cancellationToken);
        var report = new LegacyImportReport(detection.ProfileId, model.Quality, model.Findings, model.InertContent, model.RecoveredCellCount);
        var metadata = new ReadOnlyDictionary<string, string>(new Dictionary<string, string>(model.Metadata, StringComparer.OrdinalIgnoreCase));
        var charts = Array.AsReadOnly(model.Charts.ToArray());
        var cells = Array.AsReadOnly(model.Sheets.SelectMany(static sheet => sheet.Cells.Select(cell => new SpreadsheetCellContent(sheet.Name, cell))).ToArray());
        var names = Array.AsReadOnly(model.Names.Select(static name => new SpreadsheetNameContent(name)).ToArray());
        ExcelDocument? document = null;
        try {
            document = Project(model, cancellationToken);
            return new SpreadsheetImportResult(document, detection, report, metadata, charts, cells, names);
        } catch {
            document?.Dispose();
            throw;
        }
    }

    // ExcelDocument.Load calls this for input that is not an Excel package, workbook or XML spreadsheet. Returns null when
    // no legacy-spreadsheet profile matches, so the load keeps its own diagnostics for unrecognized input.
    internal static SpreadsheetImportResult? TryImport(byte[] data, SpreadsheetImportOptions? options, string? sourceName,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(data);
        SpreadsheetImportOptions effective = Prepare(options, sourceName);
        if (!effective.FormatHint.HasValue && !Adapters.Any(adapter =>
                adapter.Probe(data, effective.SourceName, effective, cancellationToken, out _) >= 50)) {
            return null;
        }
        return Import(data, effective, cancellationToken);
    }

    internal static ExcelDocument Project(LegacySpreadsheetModel model, CancellationToken cancellationToken) {
        ExcelDocument document = ExcelDocument.Create();
        try {
            if (model.DateSystem is ExcelDateSystem dateSystem) document.DateSystem = dateSystem;
            bool defaultFontImported = false;
            foreach (LegacySpreadsheetSheet sourceSheet in model.Sheets) {
                cancellationToken.ThrowIfCancellationRequested();
                ExcelSheet target = model.PreserveSheetNames
                    ? document.AddImportedSheet(sourceSheet.Name, ExcelSheetNameValidationMode.Strict)
                    : document.AddSheet(sourceSheet.Name, ExcelSheetNameValidationMode.Sanitize);
                var comments = new List<(int Row, int Column, string Text, string Author)>();
                if (!defaultFontImported && sourceSheet.StyleWorkbook?.Fonts.Count > 0) {
                    target.SetImportedDefaultFont(sourceSheet.StyleWorkbook);
                    defaultFontImported = true;
                }
                target.Batch(currentSheet => {
                    var styles = new Dictionary<ushort, uint>();
                    foreach (LegacySpreadsheetCell cell in sourceSheet.Cells) {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (!string.IsNullOrWhiteSpace(cell.Formula)) {
                            currentSheet.SetImportedFormula(cell.Row, cell.Column, cell.Formula!, cell.Value, cell.IsError);
                        } else if (cell.IsError) {
                            currentSheet.CellError(cell.Row, cell.Column, (string)cell.Value!);
                        } else if (cell.Value != null) currentSheet.CellValue(cell.Row, cell.Column, cell.Value);
                        else if (model.PreserveBlankCoordinates) currentSheet.SetImportedBlank(cell.Row, cell.Column);
                        if (cell.StyleIndex.HasValue) {
                            uint? style = ResolveStyle(cell.StyleIndex.Value);
                            if (style.HasValue) currentSheet.SetCellStyleIndex(cell.Row, cell.Column, style.Value, save: false);
                        }
                        if (cell.Alignment.HasValue) currentSheet.CellAlign(cell.Row, cell.Column, cell.Alignment.Value);
                        if (!string.IsNullOrWhiteSpace(cell.NumberFormat)) currentSheet.Cell(cell.Row, cell.Column).SetNumberFormat(cell.NumberFormat!);
                        if (!string.IsNullOrWhiteSpace(cell.Comment)) comments.Add((cell.Row, cell.Column, cell.Comment!, "Legacy source"));
                    }
                    foreach (var array in sourceSheet.ArrayFormulas) {
                        cancellationToken.ThrowIfCancellationRequested();
                        currentSheet.SetLegacyArrayFormula(array.Record.Range, array.Formula, cancellationToken);
                    }
                    if (sourceSheet.BaseColumnWidth.HasValue) currentSheet.SetImportedBaseColumnWidth(sourceSheet.BaseColumnWidth.Value);
                    if (sourceSheet.DefaultColumnWidth.HasValue && sourceSheet.DefaultColumnWidth.Value > 0) currentSheet.SetDefaultColumnWidthExact(sourceSheet.DefaultColumnWidth.Value, save: false);
                    currentSheet.SetImportedColumnLayouts(sourceSheet.Columns, ResolveStyle);
                    foreach (var row in sourceSheet.Rows.OrderBy(layout => layout.Row)) {
                        cancellationToken.ThrowIfCancellationRequested();
                        currentSheet.SetImportedRowGeometry(row.Row, row.CustomHeight ? row.Height : null, row.Hidden);
                        currentSheet.SetRowOutline(row.Row, row.OutlineLevel, row.Collapsed, save: false);
                        uint? style = row.StyleIndex.HasValue ? ResolveStyle(row.StyleIndex.Value) : null;
                        if (style.HasValue) currentSheet.SetRowStyleIndex(row.Row, style.Value, save: false);
                    }
                    if (sourceSheet.DefaultRowHeight.HasValue) currentSheet.SetDefaultRowHeightExact(sourceSheet.DefaultRowHeight.Value, sourceSheet.DefaultRowsHidden, save: false);

                    uint? ResolveStyle(ushort index) {
                        if (sourceSheet.StyleWorkbook == null) return null;
                        if (styles.TryGetValue(index, out uint projected)) return projected;
                        var format = sourceSheet.StyleWorkbook.GetEffectiveCellFormat(index);
                        if (format == null) return null;
                        projected = currentSheet.GetOrCreateLegacyCellFormatStyleIndex(sourceSheet.StyleWorkbook, format);
                        styles.Add(index, projected);
                        return projected;
                    }
                });
                cancellationToken.ThrowIfCancellationRequested();
                target.AddImportedComments(comments, cancellationToken);
            }
            foreach (LegacySpreadsheetName name in model.Names) {
                cancellationToken.ThrowIfCancellationRequested();
                if (name.ProjectedName == null) continue;
                string reference = "'" + name.SheetName.Replace("'", "''") + "'!$" + ColumnName(name.FirstColumn) + "$" + name.FirstRow.ToString(CultureInfo.InvariantCulture) + ":$" + ColumnName(name.LastColumn) + "$" + name.LastRow.ToString(CultureInfo.InvariantCulture);
                document.SetNamedRange(name.ProjectedName, reference, save: false, validationMode: ExcelDefinedNameValidationMode.Strict);
            }
            if (model.Sheets.Count == 0) document.AddSheet("Sheet1");
            return document;
        } catch {
            document.Dispose();
            throw;
        }
    }

    private static void PrepareNameProjection(LegacySpreadsheetModel model, CancellationToken cancellationToken) {
        var projected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int collisionCount = 0;
        int invalidCount = 0;
        foreach (LegacySpreadsheetName name in model.Names) {
            cancellationToken.ThrowIfCancellationRequested();
            try {
                string validated = ExcelDocument.NormalizeDefinedName(name.Name, ExcelDefinedNameValidationMode.Strict);
                if (!projected.Add(validated)) {
                    model.Metadata["UnprojectedName.Collision." + model.Metadata.Count.ToString(CultureInfo.InvariantCulture)] = name.Name;
                    collisionCount++;
                    continue;
                }
                name.ProjectedName = validated;
            } catch (ArgumentException) {
                model.Metadata["UnprojectedName.Invalid." + model.Metadata.Count.ToString(CultureInfo.InvariantCulture)] = name.Name;
                invalidCount++;
            }
        }
        if (collisionCount > 0) {
            model.Metadata["UnprojectedNameCollisionCount"] = collisionCount.ToString(CultureInfo.InvariantCulture);
            model.Findings.Add(LegacySpreadsheetAdapterBase.LossFinding("wk-name-collision", "Name", "One or more source names collided case-insensitively and were retained in the semantic snapshot without overwriting projected names; the total is available in metadata."));
        }
        if (invalidCount > 0) {
            model.Metadata["UnprojectedInvalidNameCount"] = invalidCount.ToString(CultureInfo.InvariantCulture);
            model.Findings.Add(LegacySpreadsheetAdapterBase.LossFinding("wk-name-invalid", "Name", "One or more source names were invalid Excel defined names and were retained in the semantic snapshot without silent sanitization; the total is available in metadata."));
        }
    }

    private static string ColumnName(int column) {
        string result = string.Empty;
        while (column > 0) { column--; result = (char)('A' + column % 26) + result; column /= 26; }
        return result;
    }

    private static (ILegacySpreadsheetAdapter Adapter, SpreadsheetDetection Detection) SelectAdapter(byte[] data, SpreadsheetImportOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options.FormatHint.HasValue) {
            ILegacySpreadsheetAdapter hinted = Adapters.Single(adapter => adapter.Format == options.FormatHint.Value);
            int confidence = hinted.Probe(data, options.SourceName, options, cancellationToken, out string evidence);
            return (hinted, new SpreadsheetDetection(hinted.Format, hinted.GetProfileId(data, options.Limits, cancellationToken), Math.Max(1, confidence),
                confidence == 0 ? "Explicit caller format hint." : evidence + " Explicit caller format hint confirmed the family."));
        }
        ILegacySpreadsheetAdapter? selected = null;
        string selectedReason = string.Empty;
        int selectedConfidence = 0;
        foreach (ILegacySpreadsheetAdapter adapter in Adapters) {
            cancellationToken.ThrowIfCancellationRequested();
            int confidence = adapter.Probe(data, options.SourceName, options, cancellationToken, out string reason);
            if (confidence > selectedConfidence) {
                selected = adapter;
                selectedReason = reason;
                selectedConfidence = confidence;
            }
        }
        if (selected == null || selectedConfidence < 50) {
            throw new InvalidDataException("The source does not match a supported bounded legacy-spreadsheet profile. Supply FormatHint only when the family is known.");
        }
        return (selected, new SpreadsheetDetection(selected.Format, selected.GetProfileId(data, options.Limits, cancellationToken), selectedConfidence, selectedReason));
    }

    private static SpreadsheetImportOptions Prepare(SpreadsheetImportOptions? source, string? fallbackName) {
        var options = new SpreadsheetImportOptions {
            MaxInputBytes = source?.MaxInputBytes ?? LegacyImportLimits.DefaultMaxInputBytes,
            Limits = (source?.Limits ?? new LegacyImportLimits()).Clone(),
            FormatHint = source?.FormatHint,
            SourceName = string.IsNullOrWhiteSpace(source?.SourceName) ? fallbackName : source!.SourceName,
            RequireStructured = source?.RequireStructured ?? false,
            TextEncoding = source?.TextEncoding == null ? null : (System.Text.Encoding)source.TextEncoding.Clone()
        };
        ArgumentOutOfRangeException.ThrowIfLessThan(options.MaxInputBytes, 1);
        options.Limits.MaxInputBytes = options.MaxInputBytes;
        options.Limits.Validate();
        return options;
    }
}
