using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// The slicers and timelines that a save writes, with their caches. One is left out together with its drawing object when
    /// the pivot table or table it filters isn't written, because Excel repairs a file with a slicer that filters nothing.
    /// </summary>
    internal sealed class XlsbFilterControlTable {
        private const int BrtBeginSlicersEx = 1079, BrtBeginTimelinesEx = 2087;

        private readonly XlsbWorkbook? _source;
        private readonly bool _isUndecoded;
        private readonly List<Control> _caches = new();
        private readonly Dictionary<string, List<Control>> _views = new(StringComparer.Ordinal);
        private readonly HashSet<string> _slicers = new(StringComparer.OrdinalIgnoreCase), _timelines = new(StringComparer.OrdinalIgnoreCase);

        private XlsbFilterControlTable(XlsbWorkbook? source) {
            _source = source;
            _isUndecoded = source?.HasUndecodedFilterControls == true;
        }

        /// <param name="Kind">The list that names the part.</param>
        /// <param name="PartName">The name of the native part.</param>
        /// <param name="RelationshipId">The relationship that the loaded workbook has to the part, or null.</param>
        /// <param name="Content">The native part.</param>
        private sealed record Control(XlsbFilterControlKind Kind, string PartName, string? RelationshipId, byte[] Content);

        /// <summary>Whether all slicers and timelines stay in the parts they were loaded with. True for a workbook without any.</summary>
        internal bool KeepsSource { get; private set; }

        // The names of the custom styles in the file. A slicer with another one would make Excel repair it.
        private HashSet<string> _customStyles = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>The bytes of the encoded parts.</summary>
        internal long Size => _caches.Concat(_views.Values.SelectMany(static views => views)).Sum(static control => control.Content.LongLength);

        /// <summary>What the save writes that a slicer or timeline can filter.</summary>
        internal sealed class Targets {
            /// <summary>The numbers of the tabs in the file, by the name of the sheet's part in the document.</summary>
            internal IReadOnlyDictionary<string, uint> Tabs { get; init; } = null!;

            internal XlsbPivotCacheTable PivotCaches { get; init; } = null!;

            /// <summary>The style sheet that a new file is written with.</summary>
            internal OfficeXmlNode Stylesheet { get; init; }

            /// <summary>The loaded worksheet that a worksheet of the document came from, or null for a new one.</summary>
            internal Func<ExcelSheet, XlsbSheet?> SourceSheet { get; init; } = static _ => null;

            /// <summary>Whether the tables of a worksheet aren't written as they are in the document.</summary>
            internal Func<ExcelSheet, bool> LeavesOutTables { get; init; } = null!;
        }

        internal static XlsbFilterControlTable Create(ExcelDocument document, Targets targets, XlsbPartNameAllocator names, long maximumBytes,
            XlsbRewriteParts? package = null) {
            var table = new XlsbFilterControlTable(package?.Workbook);
            ExcelPartRef workbook = ExcelPartRef.Workbook(document);
            var caches = workbook.Parts.Select(static pair => pair.Part).Where(static part => part.Kind is ExcelPartKind.SlicerCache or ExcelPartKind.TimelineCache).ToList();
            ExcelSheet[] sheets = document.Sheets.Where(static sheet => Views(sheet).Any()).ToArray();
            if (table._isUndecoded || caches.Count == 0 && sheets.Length == 0 && table._source?.FilterControls.Count is null or 0) {
                table.KeepsSource = true;
                if (caches.Count != 0 || sheets.Length != 0) {
                    XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.Slicer, null, "Native XLSB rewriting cannot add slicers or timelines to a workbook with others that could not be read.");
                }
                return table;
            }

            if (package == null) table._customStyles = Styles.XlsbFilterStyleCodec.WritableNames(targets.Stylesheet);
            foreach (XlsbFilterControlPart part in table._source?.Worksheets.SelectMany(static item => item.FilterControls) ?? Array.Empty<XlsbFilterControlPart>()) {
                foreach (OfficeXmlNode control in XlsbWorksheetMarkup.Parse(part.Definition).Children()) if (control.Attribute("style") is { } style) table._customStyles.Add(style);
            }
            var resolver = new TargetResolver(document, targets, package);
            var kinds = new Dictionary<string, XlsbFilterControlKind>(StringComparer.OrdinalIgnoreCase);
            bool unchanged = package != null;
            foreach (ExcelPartRef part in caches) {
                XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Slicer, null, () => {
                    OfficeXmlNode cache = XlsbWorksheetMarkup.Parse(XlsbPivotCacheTable.ReadMarkup(part));
                    string name = XlsbFilterControlMarkup.Text(cache, "name") ?? string.Empty;
                    XlsbFilterControlKind kind = FindCacheKind(part, cache);
                    if (kinds.ContainsKey(name)) throw new NotSupportedException($"Native XLSB generation found more than one slicer or timeline cache named '{name}'.");
                    int before = 0;
                    var tables = new List<(uint?, string)>();
                    int left = XlsbFilterControlMarkup.MapPivotTables(cache, (tab, pivotTable) => {
                        before++;
                        uint? mapped = resolver.FindPivotTable(tab, pivotTable);
                        tables.Add((mapped, pivotTable));
                        return mapped;
                    });
                    if (kind.IsTableList ? !resolver.HasColumn(XlsbFilterControlMarkup.TableColumn(cache)!.Value) : left == 0) {
                        throw new NotSupportedException($"Native XLSB generation cannot write the slicer or timeline cache '{name}' without the pivot table or table column it filters.");
                    }
                    if (left != before) {
                        XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.Slicer, null, $"Native XLSB generation disconnects the slicer or timeline cache '{name}' from a pivot table that is not written.");
                    }
                    bool kept = IsUnedited(package, part, out string? sourceName) && left == before && table.SourcePivotTables(sourceName!).SequenceEqual(tables);
                    unchanged &= kept;
                    byte[] content = kept ? package!.Workbook.RelatedParts[sourceName!].Bytes : table.Encode(kind, cache, cache.Children().ToList(), sourceName, Math.Max(1, maximumBytes - table.Size));
                    table._caches.Add(new Control(kind, sourceName ?? names.Next(kind.PartNamePrefix, kind.PartExtension), RelationshipId(table._source?.FilterControls, sourceName), content));
                    kinds.Add(name, kind);
                });
            }
            unchanged &= table._caches.Count == table._source?.FilterControls.Count;
            foreach (ExcelSheet sheet in sheets) unchanged &= table.EncodeViews(sheet, targets.SourceSheet(sheet), kinds, names, maximumBytes, package);
            if (package != null) {
                unchanged &= table._source!.Worksheets.Sum(static sheet => sheet.FilterControls.Count) == table._views.Values.Sum(static views => views.Count);
            }
            table.KeepsSource = unchanged;
            return table;
        }

        // Returns whether the worksheet keeps the parts it was loaded with.
        private bool EncodeViews(ExcelSheet sheet, XlsbSheet? source, Dictionary<string, XlsbFilterControlKind> caches, XlsbPartNameAllocator names, long maximumBytes, XlsbRewriteParts? package) {
            ExcelPartRef worksheet = ExcelPartRef.Worksheet(sheet);
            var written = new List<Control>();
            var parsed = Views(sheet).Select(static part => (Part: part, Root: XlsbWorksheetMarkup.Parse(XlsbPivotCacheTable.ReadMarkup(part)))).ToArray();
            bool unchanged = true;
            foreach (XlsbFilterControlKind kind in XlsbFilterControlKind.Worksheet) {
                var controls = new List<OfficeXmlNode>();
                var owners = new List<(ExcelPartRef Part, OfficeXmlNode Root)>();
                bool complete = true;
                foreach (var item in parsed.Where(item => item.Part.Kind == kind.Part)) {
                    int before = controls.Count;
                    foreach (OfficeXmlNode control in item.Root.Children().ToList()) {
                        string cacheName = XlsbFilterControlMarkup.Text(control, "cache") ?? string.Empty;
                        bool known = caches.TryGetValue(cacheName, out XlsbFilterControlKind? cache);
                        if (known && cache!.IsTableList == kind.IsTableList && cache.IsTimeline == kind.IsTimeline) {
                            if (control.Attribute("style") is { } style && !IsBuiltInStyle(style, kind.IsTimeline) && !_customStyles.Contains(style)) {
                                // Files of earlier versions can have a name that Excel doesn't know for its own style.
                                string renamed = kind.IsTimeline ? ExcelDocument.NormalizeTimelineStyle(style) : style;
                                control.SetAttribute("style", IsBuiltInStyle(renamed, kind.IsTimeline) ? renamed : null);
                                complete = false;
                            }
                            controls.Add(control);
                            continue;
                        }
                        complete = false;
                        // The slicers of tables and of pivot tables are in different lists.
                        if (known && cache!.IsTimeline == kind.IsTimeline) continue;
                        if (kind.IsTableList) continue; // reported with the list of pivot tables
                        XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.Slicer, sheet, $"Native XLSB generation leaves out {(kind.IsTimeline ? "timeline" : "slicer")} "
                            + $"'{XlsbFilterControlMarkup.Text(control, "name")}' on worksheet '{sheet.Name}' because its cache '{cacheName}' is not written.");
                        control.Remove();
                    }
                    if (controls.Count != before) owners.Add(item);
                }
                if (controls.Count == 0) continue;
                XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Slicer, sheet, () => {
                    if (kind.IsTimeline && owners.Count != 1) throw new NotSupportedException($"Native XLSB generation supports one part with timelines on worksheet '{sheet.Name}'.");
                    bool kept = IsUnedited(package, owners[0].Part, out string? sourceName) && complete && owners.Count == 1;
                    // A part with slicers of both lists becomes two.
                    if (sourceName != null && written.Exists(control => control.PartName == sourceName)) sourceName = null;
                    unchanged &= kept;
                    byte[] content = kept ? _source!.RelatedParts[sourceName!].Bytes : Encode(kind, owners[0].Root, controls, sourceName, Math.Max(1, maximumBytes - Size - written.Sum(static control => control.Content.LongLength)));
                    written.Add(new Control(kind, sourceName ?? names.Next(kind.PartNamePrefix, kind.PartExtension), RelationshipId(source?.FilterControls, sourceName), content));
                    foreach (OfficeXmlNode control in controls) (kind.IsTimeline ? _timelines : _slicers).Add(XlsbFilterControlMarkup.Text(control, "name") ?? string.Empty);
                });
            }
            if (written.Count != 0) _views.Add(worksheet.Name, written);
            return unchanged;
        }

        private byte[] Encode(XlsbFilterControlKind kind, OfficeXmlNode root, IEnumerable<OfficeXmlNode> controls, string? sourceName, long maximumBytes) {
            if (sourceName != null && _source!.PartiallyDecodedParts.Contains(sourceName)) {
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.Slicer, null, $"Native XLSB rewriting cannot keep the settings of newer Excel versions in the changed slicer part '{sourceName}'.");
            }
            if (kind.IsTimeline) return XlsbFilterControlMarkup.CreatePart(root);
            return kind.Part == ExcelPartKind.SlicerCache ? XlsbSlicerCodec.WriteCache(root, maximumBytes) : XlsbSlicerCodec.WriteSlicers(controls, maximumBytes);
        }

        private static bool IsUnedited(XlsbRewriteParts? package, ExcelPartRef part, out string? sourceName) {
            sourceName = package != null && package.TryGetSourceName(part, out string found) ? found : null;
            return sourceName != null && package!.IsUnedited(part);
        }

        // The pivot tables of a loaded cache with the tab numbers in its native part.
        private List<(uint?, string)> SourcePivotTables(string sourceName) {
            var tables = new List<(uint?, string)>();
            XlsbFilterControlMarkup.MapPivotTables(XlsbWorksheetMarkup.Parse(_source!.FilterControls.Find(control => control.PartName == sourceName)!.Definition), (tab, name) => {
                tables.Add((_source.Sheets[(int)tab - 1].TabId, name));
                return tab;
            });
            return tables;
        }

        private static XlsbFilterControlKind FindCacheKind(ExcelPartRef part, OfficeXmlNode cache) {
            bool isTable = part.Kind == ExcelPartKind.SlicerCache && XlsbFilterControlMarkup.TableColumn(cache) != null;
            return XlsbFilterControlKind.Workbook.First(kind => kind.Part == part.Kind && kind.IsTableList == isTable);
        }

        private static string? RelationshipId(IEnumerable<XlsbFilterControlPart>? controls, string? sourceName) =>
            sourceName == null ? null : controls?.FirstOrDefault(control => control.PartName == sourceName)?.RelationshipId;

        private static bool IsBuiltInStyle(string name, bool isTimeline) {
            string prefix = isTimeline ? "TimeSlicerStyle" : "SlicerStyle";
            if (!name.StartsWith(prefix, StringComparison.Ordinal) || name.Length < prefix.Length + 2) return false;
            string family = name.Substring(prefix.Length, name.Length - prefix.Length - 1);
            char number = name[name.Length - 1];
            return family is "Light" or "Dark" && number is >= '1' and <= '6' || !isTimeline && family == "Other" && number is '1' or '2';
        }

        private static IEnumerable<ExcelPartRef> Views(ExcelSheet sheet) =>
            ExcelPartRef.WorksheetForMetadata(sheet).Parts.Select(static pair => pair.Part).Where(static part => part.Kind is ExcelPartKind.Slicers or ExcelPartKind.Timeline);

        /// <summary>The slicer and timeline caches of <paramref name="document"/>.</summary>
        internal static Dictionary<string, ExcelPartRef> CachesByName(ExcelDocument document) {
            var caches = new Dictionary<string, ExcelPartRef>(StringComparer.OrdinalIgnoreCase);
            foreach (var (_, part) in ExcelPartRef.Workbook(document).Parts) {
                if (part.Kind is ExcelPartKind.SlicerCache or ExcelPartKind.TimelineCache) caches[ReadName(XlsbPivotCacheTable.ReadMarkup(part))] = part;
            }
            return caches;
        }

        internal static string ReadName(byte[] cache) => XlsbFilterControlMarkup.Text(XlsbWorksheetMarkup.Parse(cache), "name") ?? string.Empty;

        #region Drawings

        /// <summary>
        /// The drawing without the objects of slicers and timelines that aren't written, or null when it needs no change.
        /// Refuses to change a loaded drawing whose slicers could not be read.
        /// </summary>
        internal byte[]? FilterDrawing(ExcelPartRef drawing) {
            if (_isUndecoded && _source!.RelatedParts.Any(part => part.Value.ProjectedBytes != null && _source.ProjectionPartUris.TryGetValue(part.Key, out string? uri) && uri == drawing.Name)) {
                throw new NotSupportedException("Native XLSB rewriting cannot change a drawing with slicers or timelines that could not be read.");
            }
            return XlsbFilterControlMarkup.RemoveFrames(XlsbPartGraphCopier.ReadContent(drawing), (isTimeline, name) => (isTimeline ? _timelines : _slicers).Contains(name));
        }

        #endregion

        #region Worksheets

        /// <summary>Adds the parts of a new worksheet and the records that name them.</summary>
        internal static void Append(XlsbWorksheetFeatureRecords records, XlsbWorksheetFeatureContext context) {
            if (context.FilterControls is { } table) records.FutureRecords.AddRange(table.AppendParts(context.Sheet, context.Parts, static _ => true));
        }

        private IEnumerable<XlsbGeneratedRecord> AppendParts(ExcelSheet sheet, XlsbWorksheetPackageParts? parts, Func<XlsbFilterControlKind, bool> filter) {
            if (!_views.TryGetValue(ExcelPartRef.WorksheetForMetadata(sheet).Name, out List<Control>? views)) return Array.Empty<XlsbGeneratedRecord>();
            if (parts == null) throw new NotSupportedException($"Native XLSB generation cannot add the slicers of worksheet '{sheet.Name}'.");
            return views.Where(view => filter(view.Kind)).SelectMany(view => view.Kind.Records(new[] { AddPart(parts, view) })).ToArray();
        }

        /// <summary>Replaces the slicers and timelines of a loaded worksheet and returns the edits of its records.</summary>
        internal IReadOnlyList<XlsbRecordBlockEdit> Rewrite(ExcelSheet sheet, XlsbSheet source, XlsbWorksheetPackageParts parts) => new[] {
            new XlsbRecordBlockEdit(BrtBeginSlicersEx, XlsbFutureRecord.BrtFRTEnd, AppendParts(sheet, parts, static kind => !kind.IsTimeline).ToArray()),
            new XlsbRecordBlockEdit(BrtBeginTimelinesEx, XlsbFutureRecord.BrtFRTEnd, AppendParts(sheet, parts, static kind => kind.IsTimeline).ToArray()),
        };

        /// <summary>Whether a loaded worksheet has slicers or timelines to replace, or gets some.</summary>
        internal bool Changes(ExcelSheet sheet, XlsbSheet source) => !KeepsSource && (source.FilterControls.Count != 0 || _views.ContainsKey(ExcelPartRef.WorksheetForMetadata(sheet).Name));

        private static string AddPart(XlsbWorksheetPackageParts parts, Control control) {
            parts.AddPart(new XlsbGeneratedPart(control.PartName, control.Kind.ContentType, control.Content));
            return parts.AddRelationship(control.Kind.RelationshipType, control.PartName, control.RelationshipId);
        }

        #endregion

        #region Workbook

        /// <summary>Adds the caches to a new package and returns the records that list them.</summary>
        internal IReadOnlyList<XlsbGeneratedRecord> AppendCaches(XlsbWorksheetPackageParts parts) {
            var ids = _caches.Select(cache => (cache.Kind, Id: AddPart(parts, cache))).ToArray();
            return XlsbFilterControlKind.Workbook.SelectMany(kind => kind.Records(ids.Where(item => item.Kind == kind).Select(static item => item.Id).ToArray())).ToArray();
        }

        /// <summary>Replaces the caches of a loaded workbook and returns the workbook part that lists them.</summary>
        internal byte[] RewriteCaches(XlsbRewriteParts package, string workbookPart, byte[] workbook, long maximumBytes) {
            if (KeepsSource) return workbook;
            string[] removed = _source!.FilterControls.Select(static control => control.RelationshipId).ToArray();
            XlsbWorksheetPackageParts parts = package.Open(workbookPart, removed);
            var references = _caches.Select(cache => (cache.Kind, AddPart(parts, cache))).ToArray();
            package.Commit(parts, removed);
            return XlsbFilterControlKind.RewriteWorkbook(workbook, references, maximumBytes);
        }

        #endregion

        /// <summary>Finds what slicer and timeline caches name in the document and whether the save writes it.</summary>
        private sealed class TargetResolver {
            private readonly Targets _targets;
            private readonly XlsbRewriteParts? _package;
            private readonly Dictionary<uint, ExcelPartRef> _sheets = new();
            private readonly Dictionary<ExcelPartRef, ExcelSheet> _worksheets;
            private readonly Dictionary<(uint, string), uint?> _pivotTables = new();

            internal TargetResolver(ExcelDocument document, Targets targets, XlsbRewriteParts? package) {
                _targets = targets;
                _package = package;
                ExcelPartRef workbook = ExcelPartRef.Workbook(document);
                foreach (OfficeXmlNode sheet in XlsbWorkbookMarkup.Child(workbook.Root, "sheets").Children(OfficeXmlNamespaces.SpreadsheetML, "sheet")) {
                    ExcelPartRef part = workbook.GetPartById(sheet.Attribute(OfficeXmlNamespaces.Relationships, "id"));
                    if (part.Exists && sheet.UInt32Attribute("sheetId") is uint id) _sheets[id] = part;
                }
                _worksheets = document.Sheets.ToDictionary(static sheet => ExcelPartRef.WorksheetForMetadata(sheet));
            }

            /// <summary>The number in the file of the tab with a pivot table, or null when the save doesn't write that pivot table.</summary>
            internal uint? FindPivotTable(uint sheetId, string name) {
                if (_pivotTables.TryGetValue((sheetId, name), out uint? known)) return known;
                uint? tab = null;
                if (_sheets.TryGetValue(sheetId, out ExcelPartRef part) && _worksheets.TryGetValue(part, out ExcelSheet? sheet) && _targets.Tabs.TryGetValue(part.Name, out uint number)) {
                    ExcelPartRef table = part.PartsOfKind(ExcelPartKind.Pivot).FirstOrDefault(item => string.Equals(XlsbPivotCacheTable.ReadName(item), name, StringComparison.OrdinalIgnoreCase));
                    if (table.Exists && _targets.PivotCaches.Writes(table, sheet, _package)) tab = number;
                }
                _pivotTables.Add((sheetId, name), tab);
                return tab;
            }

            internal bool HasColumn((uint Table, uint Column) target) {
                foreach (KeyValuePair<ExcelPartRef, ExcelSheet> sheet in _worksheets) {
                    foreach (ExcelPartRef part in sheet.Key.PartsOfKind(ExcelPartKind.Table)) {
                        if (part.Root.UInt32Attribute("id") != target.Table) continue;
                        if (!HasColumn(part.Root, target.Column)) return false;
                        // Edited tables that can't be written stay as they were loaded.
                        return !_targets.LeavesOutTables(sheet.Value) || _package?.Workbook.Tables.TryGetValue(target.Table, out XlsbTable? loaded) == true && HasColumn(loaded.Definition, target.Column);
                    }
                }
                return false;
            }

            private static bool HasColumn(OfficeXmlNode table, uint column) => table.Child(OfficeXmlNamespaces.SpreadsheetML, "tableColumns")
                .Children(OfficeXmlNamespaces.SpreadsheetML, "tableColumn").ToList().Any(item => item.UInt32Attribute("id") == column);
        }
    }
}
