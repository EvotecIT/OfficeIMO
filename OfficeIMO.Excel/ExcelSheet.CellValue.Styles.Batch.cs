using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Model;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static readonly AsyncLocal<StyleBatch?> CurrentStyleBatch = new();

        internal static void InvalidateAttachedCellFormats(Stylesheet stylesheet, OpenXmlCompositeElement formats) {
            StyleBatch.InvalidateCellFormats(stylesheet);
            InvalidateAutomaticCellFormatCaches(formats);
        }

        // Style writers run under the workbook write lock, so one index per stylesheet can outlive a single call.
        // Rollback replaces the stylesheet root and therefore starts a new index.
        private static readonly ConditionalWeakTable<Stylesheet, StyleBatch> StyleWriters = new();

        /// <summary>Indexes style primitives and saves the stylesheet once while a converter writes one sheet.</summary>
        internal IDisposable BeginStyleBatch() {
            var workbookPart = _excelDocument.WorkbookPartRoot ?? throw new InvalidOperationException("WorkbookPart is null");
            var stylesPart = workbookPart.WorkbookStylesPart ?? workbookPart.AddNewPart<WorkbookStylesPart>();
            Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);
            var batch = new StyleBatch(workbookPart, CurrentStyleBatch.Value, stylesheet) { PrimitivesEnsured = true };
            CurrentStyleBatch.Value = batch;
            return batch;
        }

        /// <summary>
        /// Starts a style scope for <see cref="Batch"/> and range edits. The scope
        /// binds to the stylesheet only when a style call reaches it and saves the stylesheet only when it changed, so
        /// a batch that writes values alone neither loads nor rewrites the stylesheet. Number formats keep the rule of
        /// a single call, so cell formats are identical with or without the batch.
        /// </summary>
        private IDisposable? TryBeginStyleBatch() {
            var workbookPart = _excelDocument.WorkbookPartRoot;
            var batch = new StyleBatch(workbookPart, CurrentStyleBatch.Value, stylesheet: null);
            CurrentStyleBatch.Value = batch;
            return batch;
        }

        /// <summary>
        /// Runs a range edit under one write lock and one lazily bound style scope. Unlike <see cref="Batch"/>, it
        /// joins a write lock that another sheet's batch already holds.
        /// </summary>
        internal void RangeEdit(Action edit) {
            WriteLockConditional(() => {
                using (TryBeginStyleBatch()) {
                    edit();
                }
            });
        }

        private static StyleBatch? BatchFor(Stylesheet stylesheet) =>
            CurrentStyleBatch.Value is { } batch && batch.Matches(stylesheet) ? batch : null;

        /// <summary>
        /// Returns the index that serves style writes: the active batch, or the stylesheet's own writer index.
        /// Only write paths may use it, because reads are not serialized against the index being rebuilt.
        /// </summary>
        private static StyleBatch WriterFor(Stylesheet stylesheet) =>
            BatchFor(stylesheet) ?? StyleWriters.GetValue(stylesheet, static target => new StyleBatch(target));

        /// <summary>Records a style change, joining the active matching workbook's style batch when there is one.</summary>
        internal static void SaveStylesheet(WorkbookStylesPart stylesPart) {
            if (stylesPart.Stylesheet is { } stylesheet && BatchFor(stylesheet) is { } batch) {
                batch.MarkModified();
                return;
            }
            if (stylesPart.Stylesheet != null) DeferStylesheetSave(stylesPart);
        }

        // Serializing the whole stylesheet after every new format made styling many cells quadratic. Everything in
        // the library that reads styles uses the loaded stylesheet; the part stream is written once, before a save,
        // a package copy or a snapshot reads it and before the package is handed out (ExcelDocument.CommitPendingStylesheet).
        // A package already handed out can be read at any time, so its stylesheet is still written on every change.
        private static readonly ConditionalWeakTable<WorkbookStylesPart, object> PendingStylesheetSaves = new();
        private static readonly ConditionalWeakTable<OpenXmlPackage, object> ExposedPackages = new();
        private static readonly object PendingStylesheetSave = new();

        /// <summary>Whether a caller holds this package through <see cref="ExcelDocument.OpenXmlDocument"/> and may edit it directly.</summary>
        internal static bool IsPackageExposed(OpenXmlPackage package) => ExposedPackages.TryGetValue(package, out _);

        private static void DeferStylesheetSave(WorkbookStylesPart stylesPart) {
            if (IsPackageExposed(stylesPart.OpenXmlPackage)) {
                stylesPart.Stylesheet?.Save();
                return;
            }
            PendingStylesheetSaves.GetValue(stylesPart, static _ => PendingStylesheetSave);
        }

        /// <summary>Writes every later stylesheet change of <paramref name="package"/> at once, because a caller holds it.</summary>
        internal static void MarkPackageExposed(OpenXmlPackage package) => ExposedPackages.GetValue(package, static _ => PendingStylesheetSave);

        /// <summary>Writes a stylesheet whose save was deferred to its part.</summary>
        internal static void CommitPendingStylesheet(WorkbookStylesPart? stylesPart) {
            if (stylesPart == null || !PendingStylesheetSaves.TryGetValue(stylesPart, out _)) return;
            PendingStylesheetSaves.Remove(stylesPart);
            if (stylesPart.IsRootElementLoaded) stylesPart.Stylesheet?.Save();
        }

        private sealed class StyleBatch : IDisposable {
            private readonly WorkbookPart? _workbookPart;
            private readonly int _ownerThreadId = Environment.CurrentManagedThreadId;
            private readonly StyleBatch? _parent;
            private List<CellFormat>? _cellFormats;
            private Dictionary<string, uint>? _cellFormatIndexes;
            private List<Border>? _borders;
            private Dictionary<string, uint>? _borderIndexes;
            private Borders? _bordersElement;
            private List<Fill>? _fills;
            private Dictionary<string, uint>? _fillIndexes;
            private List<DocumentFormat.OpenXml.Spreadsheet.Font>? _fonts;
            private Dictionary<string, uint>? _fontIndexes;
            private Dictionary<(LegacyXlsWorkbook Workbook, LegacyXlsFont Font, uint BaseFont), uint>? _legacyFontIndexes;
            private Dictionary<string, uint>? _numberFormatIds;
            private Dictionary<(uint BaseIndex, string Operation, string? Argument), uint>? _derivedFormatIndexes;
            private OpenXmlCompositeElement? _cellFormatsElement;
            private OpenXmlElement? _lastCellFormat;
            private uint? _declaredCellFormatCount;
            private int _numberFormatCount = -1;
            // Held wider than an ID, so the successor of the last one is not kept as a wrapped value.
            private ulong _nextNumberFormatId;
            private readonly bool _saveOnDispose;
            private Stylesheet? _stylesheet;
            private bool _modified;
            private bool _disposed;

            /// <param name="workbookPart">Workbook whose styles the batch indexes, including a styles part created during the batch.</param>
            /// <param name="parent">Batch to restore when this one ends.</param>
            /// <param name="stylesheet">The loaded stylesheet for an eager batch that always saves it when it ends;
            /// null for a lazy scope that binds on the first style call and saves only a changed stylesheet.</param>
            internal StyleBatch(WorkbookPart workbookPart, StyleBatch? parent, Stylesheet? stylesheet) {
                _workbookPart = workbookPart;
                _parent = parent;
                _stylesheet = stylesheet;
                _saveOnDispose = stylesheet is not null;
            }

            /// <summary>Creates the long-lived writer index of one stylesheet. It has no scope and never saves.</summary>
            internal StyleBatch(Stylesheet stylesheet) {
                _stylesheet = stylesheet;
            }

            internal Stylesheet Stylesheet => _stylesheet ?? throw new InvalidOperationException("The style batch is not bound to a stylesheet.");

            /// <summary>Whether the default fonts, fills, borders and formats were ensured for this batch.</summary>
            internal bool PrimitivesEnsured { get; set; }

            /// <summary>Whether this batch serves <paramref name="stylesheet"/>; a lazy scope binds to it on first use.</summary>
            internal bool Matches(Stylesheet stylesheet) {
                if (_disposed || _ownerThreadId != Environment.CurrentManagedThreadId) return false;
                if (_stylesheet is not null) return ReferenceEquals(_stylesheet, stylesheet);
                if (stylesheet.OpenXmlPart is null || !ReferenceEquals(stylesheet.OpenXmlPart, _workbookPart!.WorkbookStylesPart)) return false;
                _stylesheet = stylesheet;
                return true;
            }

            /// <summary>Records that the stylesheet changed, so the batch saves it when it ends.</summary>
            internal void MarkModified() => _modified = true;

            /// <summary>
            /// Looks up the format index an <paramref name="operation"/> produced earlier in this batch for a cell that
            /// started from <paramref name="baseIndex"/>. Formats, fonts and fills are only appended while the batch is
            /// open, so the same starting format and operation always resolve to the same index.
            /// </summary>
            internal bool TryGetDerivedFormat(uint baseIndex, string operation, string? argument, out uint index) {
                RefreshCellFormats();
                return _derivedFormatIndexes!.TryGetValue((baseIndex, operation, argument), out index);
            }

            /// <summary>Records the format index <paramref name="operation"/> produced for <paramref name="baseIndex"/>.</summary>
            internal void SetDerivedFormat(uint baseIndex, string operation, string? argument, uint index) {
                RefreshCellFormats();
                _derivedFormatIndexes![(baseIndex, operation, argument)] = index;
            }

            internal CellFormat? CellFormat(uint index) {
                RefreshCellFormats();
                return index < _cellFormats!.Count ? _cellFormats[(int)index] : null;
            }

            internal uint CellFormatIndex(CellFormat candidate) {
                RefreshCellFormats();
                string key = candidate.OuterXml;
                if (_cellFormatIndexes!.TryGetValue(key, out uint index)) return index;
                var formats = _cellFormatsElement!;
                index = (uint)_cellFormats!.Count;
                var last = OfficeXmlNode.FromSdk(formats.LastChild);
                var extension = last.Is(OfficeXmlNamespaces.SpreadsheetML, "extLst")
                    ? formats.LastChild : null;
                formats.InsertBefore(candidate, extension);
                _cellFormats.Add(candidate);
                _lastCellFormat = formats.LastChild;
                _cellFormatIndexes.Add(key, index);
                _declaredCellFormatCount = (uint)_cellFormats.Count;
                SetCellFormatCount(formats, _declaredCellFormatCount.Value);
                _modified = true;
                return index;
            }

            internal Border? Border(uint index) {
                RefreshBorders();
                return index < _borders!.Count ? _borders[(int)index] : null;
            }

            internal uint BorderIndex(Border candidate) {
                RefreshBorders();
                string key = candidate.OuterXml;
                if (_borderIndexes!.TryGetValue(key, out uint index)) return index;
                var borders = Stylesheet.Borders!;
                index = (uint)_borders!.Count;
                borders.Append(candidate);
                _borders.Add(candidate);
                _borderIndexes.Add(key, index);
                borders.Count = (uint)_borders.Count;
                _modified = true;
                return index;
            }

            private void RefreshBorders() {
                var borders = Stylesheet.Borders ??= new Borders(new Border());
                if (_borders is not null && ReferenceEquals(borders, _bordersElement)
                    && _borders.Count == borders.ChildElements.Count) return;
                _bordersElement = borders;
                _borders = borders.Elements<Border>().ToList();
                _borderIndexes = IndexXml(_borders);
                _derivedFormatIndexes?.Clear();
            }

            internal uint FillIndex(Fill candidate) {
                var fills = Stylesheet.Fills ??= new Fills();
                if (_fills is null || _fills.Count != fills.ChildElements.Count) {
                    _fills = fills.Elements<Fill>().ToList();
                    _fillIndexes = IndexXml(_fills);
                    _derivedFormatIndexes?.Clear();
                }
                string key = candidate.OuterXml;
                if (_fillIndexes!.TryGetValue(key, out uint index)) return index;
                index = (uint)_fills.Count;
                fills.Append(candidate);
                _fills.Add(candidate);
                _fillIndexes.Add(key, index);
                fills.Count = (uint)_fills.Count;
                _modified = true;
                return index;
            }

            internal DocumentFormat.OpenXml.Spreadsheet.Font? Font(uint index) {
                RefreshFonts();
                return index < _fonts!.Count ? _fonts[(int)index] : null;
            }

            internal uint FontIndex(DocumentFormat.OpenXml.Spreadsheet.Font candidate) {
                RefreshFonts();
                string key = candidate.OuterXml;
                if (_fontIndexes!.TryGetValue(key, out uint index)) return index;
                var fonts = Stylesheet.Fonts!;
                index = (uint)_fonts!.Count;
                fonts.Append(candidate);
                _fonts.Add(candidate);
                _fontIndexes.Add(key, index);
                fonts.Count = (uint)_fonts.Count;
                _modified = true;
                return index;
            }

            internal bool TryGetLegacyFont(LegacyXlsWorkbook workbook, LegacyXlsFont font, uint baseFont, out uint index) {
                RefreshFonts();
                _legacyFontIndexes ??= new();
                return _legacyFontIndexes.TryGetValue((workbook, font, baseFont), out index);
            }

            internal void RememberLegacyFont(LegacyXlsWorkbook workbook, LegacyXlsFont font, uint baseFont, uint index) {
                _legacyFontIndexes![(workbook, font, baseFont)] = index;
            }

            internal uint NumberFormatId(string code) {
                // Reject before attaching anything, so a refused code leaves the stylesheet unchanged.
                ExcelTextValidation.ThrowIfUnpairedSurrogate(code, nameof(code), "Number format");
                var formats = Stylesheet.NumberingFormats ??= new NumberingFormats();
                if (_numberFormatIds is null || _numberFormatCount != formats.ChildElements.Count) {
                    _numberFormatIds = new Dictionary<string, uint>(StringComparer.Ordinal);
                    uint maximumId = 0;
                    foreach (NumberingFormat format in formats.Elements<NumberingFormat>()) {
                        if (format.FormatCode?.Value is string existing && format.NumberFormatId?.Value is uint id) {
                            if (!_numberFormatIds.ContainsKey(existing)) _numberFormatIds.Add(existing, id);
                            maximumId = Math.Max(maximumId, id);
                        }
                    }
                    _numberFormatCount = formats.ChildElements.Count;
                    _nextNumberFormatId = _numberFormatCount == 0 ? 164UL : maximumId + 1UL;
                }
                if (_numberFormatIds.TryGetValue(code, out uint existingId)) return existingId;
                // Past the last ID the allocation throws rather than reuse a built-in one.
                uint newId = checked((uint)_nextNumberFormatId);
                _nextNumberFormatId++;
                formats.Append(new NumberingFormat { NumberFormatId = newId, FormatCode = code });
                _numberFormatIds.Add(code, newId);
                formats.Count = (uint)++_numberFormatCount;
                _modified = true;
                return newId;
            }

            private void RefreshCellFormats() {
                // Writers update the count even when appending before a terminal extension.
                // Replacements in place go through InvalidateCellFormats.
                var formats = FindCellFormatsElement(Stylesheet) ?? (Stylesheet.CellFormats = new CellFormats(new CellFormat()));
                uint? declaredCount = OfficeXmlNode.FromSdk(formats).UInt32Attribute("count");
                if (_cellFormats is not null
                    && ReferenceEquals(formats, _cellFormatsElement)
                    && ReferenceEquals(formats.LastChild, _lastCellFormat)
                    && declaredCount == _declaredCellFormatCount) return;
                _cellFormatsElement = formats;
                _lastCellFormat = formats.LastChild;
                _declaredCellFormatCount = declaredCount;
                _cellFormats = EnumerateCellFormats(formats).ToList();
                _cellFormatIndexes = IndexXml(_cellFormats);
                _derivedFormatIndexes = new Dictionary<(uint BaseIndex, string Operation, string? Argument), uint>();
            }

            /// <summary>Discards cached bases and derivations when named styles replace formats without changing the count.</summary>
            internal void InvalidateCellFormats() {
                _cellFormats = null;
                _cellFormatIndexes = null;
                _derivedFormatIndexes = null;
            }

            internal static void InvalidateCellFormats(Stylesheet stylesheet) {
                for (StyleBatch? batch = CurrentStyleBatch.Value; batch != null; batch = batch._parent) {
                    if (batch.Matches(stylesheet)) batch.InvalidateCellFormats();
                }
                if (StyleWriters.TryGetValue(stylesheet, out StyleBatch? writer)) writer.InvalidateCellFormats();
            }

            private void RefreshFonts() {
                var fonts = Stylesheet.Fonts ??= new Fonts(new DocumentFormat.OpenXml.Spreadsheet.Font());
                if (_fonts is not null && _fonts.Count == fonts.ChildElements.Count) return;
                _fonts = fonts.Elements<DocumentFormat.OpenXml.Spreadsheet.Font>().ToList();
                _fontIndexes = IndexXml(_fonts);
                _legacyFontIndexes?.Clear();
                _derivedFormatIndexes?.Clear();
            }

            private static Dictionary<string, uint> IndexXml<T>(List<T> elements) where T : DocumentFormat.OpenXml.OpenXmlElement {
                var indexes = new Dictionary<string, uint>(elements.Count, StringComparer.Ordinal);
                for (int index = 0; index < elements.Count; index++) {
                    string key = elements[index].OuterXml;
                    if (!indexes.ContainsKey(key)) indexes.Add(key, (uint)index);
                }
                return indexes;
            }

            public void Dispose() {
                if (_disposed) return;
                if (!ReferenceEquals(CurrentStyleBatch.Value, this))
                    throw new InvalidOperationException("Style batches must be disposed in their creation order.");
                CurrentStyleBatch.Value = _parent;
                _disposed = true;
                if (_stylesheet is null || !(_saveOnDispose || _modified)) return;
                // A stylesheet replaced inside the batch was saved by whoever replaced it; never write the old one back.
                if (!ReferenceEquals(_workbookPart!.WorkbookStylesPart?.Stylesheet, _stylesheet)) return;
                if (_parent?.Matches(_stylesheet) == true) {
                    _parent.MarkModified();
                } else {
                    DeferStylesheetSave(_workbookPart.WorkbookStylesPart!);
                }
            }
        }
    }
}
