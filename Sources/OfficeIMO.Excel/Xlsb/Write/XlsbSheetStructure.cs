using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using System.Xml.Linq;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>Rebinds native tab identities and package relationships while retaining the original binary record graph.</summary>
internal sealed class XlsbSheetStructure {
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string WorksheetType = "application/vnd.ms-excel.worksheet";
    private readonly XlsbWorkbook _source;
    private readonly uint? _activeTab;
    private readonly uint? _firstSheet;
    private readonly OfficeXmlNode _views;
    internal IReadOnlyList<ExcelLegacySheetBindings.Binding> Bindings { get; }
    internal Dictionary<string, string> PartNames { get; } = new(StringComparer.Ordinal);
    internal Dictionary<string, string> NewCodeNames { get; } = new(StringComparer.Ordinal);
    internal bool Changed { get; }
    internal XlsbKeptContent Kept { get; }
    /// <summary>The parts of the loaded sheets that the document no longer has.</summary>
    internal IEnumerable<string> RemovedParts => _source.Sheets.Where((_, index) => Map(index) < 0).Select(static sheet => sheet.PartName).OfType<string>();

    /// <summary>A VBA project set after loading, with the modules of added and removed worksheets, or null when it needs no change.</summary>
    internal byte[]? ReplacedVbaProject { get; private set; }
    internal XlsbDefinedNameRewrite Names { get; }
    internal XlsbExternalLinkTable ExternalLinks { get; }
    internal XlsbSourceFormulas SourceFormulas { get; }
    internal XlsbReferenceMap References { get; }

    /// <param name="document">The workbook being saved.</param>
    /// <param name="source">The workbook as it was loaded.</param>
    /// <param name="kept">Edited content that stays as it was loaded, because the edit can't be written.</param>
    internal XlsbSheetStructure(ExcelDocument document, XlsbWorkbook source, XlsbKeptContent? kept = null) {
        Kept = kept ?? new XlsbKeptContent();
        _source = source; Bindings = document.NativeXlsbPreservation.ReadCurrent(document);
        // The workbook view's active and first tab, set by activation or by hiding the active sheet, are written over
        // the source view record; other view settings keep their source values.
        _views = XlsbWorkbookMarkup.Child(XlsbWorkbookMarkup.Root(document), XlsbWorkbookViewWriter.ElementName);
        OfficeXmlNode view = _views.Child(OfficeXmlNamespaces.SpreadsheetML, "workbookView");
        _activeTab = XlsbWorkbookMarkup.ReadUInt32(view, "activeTab");
        _firstSheet = XlsbWorkbookMarkup.ReadUInt32(view, "firstSheet");
        if (Bindings.Count == 0 || Bindings.Count > 32767 || Bindings.Select(binding => binding.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count() != Bindings.Count)
            throw new NotSupportedException("Native XLSB requires a nonempty collection of uniquely named sheets.");
        ExternalLinks = XlsbExternalLinkTable.Create(document, source);
        References = new XlsbReferenceMap(document, source, Bindings, Kept, ExternalLinks);
        SourceFormulas = new XlsbSourceFormulas(source, Bindings, ExternalLinks, References);
        Names = new XlsbDefinedNameRewrite(document, source, Bindings, Map, Kept, SourceFormulas);
        Changed = Names.HasRemoved || References.TableColumns.Count != 0 || References.ExternalNames.Count != 0 || _activeTab.HasValue || _firstSheet.HasValue || Bindings.Count != source.Sheets.Count || Bindings.Any(binding => binding.Original == null || binding.Original.NativeIndex != binding.Index
            || binding.Name != binding.Original.Name || binding.State != source.Sheets[binding.Original.NativeIndex].State);
        BindNames();
        foreach (var binding in Bindings.Where(binding => binding.Original != null))
            PartNames.Add(binding.Part.Name, source.Sheets[binding.Original!.NativeIndex].PartName!);
    }

    /// <summary>Assigns each source name its position among the names that stay.</summary>
    internal void BindNames() => References.BindNames(_source.DefinedNames.Count, Names.Removes);

    /// <summary>The numbers of the tabs in the file, by the name of the sheet's part in the document. Loaded sheets keep theirs.</summary>
    internal IReadOnlyDictionary<string, uint> TabIds() {
        uint next = _source.Sheets.Select(static sheet => sheet.TabId).DefaultIfEmpty().Max();
        return Bindings.ToDictionary(static binding => binding.Part.Name, binding => binding.Original == null ? checked(++next) : _source.Sheets[binding.Original.NativeIndex].TabId, StringComparer.Ordinal);
    }

    internal int Map(int oldIndex) => Bindings.FirstOrDefault(binding => binding.Original?.NativeIndex == oldIndex)?.Index ?? -1;

    internal void PreparePackage(ExcelDocument document, string workbookPartName, IReadOnlyCollection<string> existingNames,
        byte[] workbookBytes, byte[] relationshipBytes, byte[] contentTypeBytes, IDictionary<string, byte[]> replacements, ISet<string> deletions, long maximumBytes) {
        if (!Changed) return;
        var relationships = XDocument.Load(new MemoryStream(relationshipBytes));
        var types = XDocument.Load(new MemoryStream(contentTypeBytes));
        var ids = new HashSet<string>(relationships.Root!.Elements().Select(element => (string?)element.Attribute("Id") ?? string.Empty), StringComparer.Ordinal);
        var paths = new HashSet<string>(existingNames, StringComparer.OrdinalIgnoreCase);
        IReadOnlyDictionary<string, uint> tabIds = TabIds();
        string directory = workbookPartName.Substring(0, Math.Max(0, workbookPartName.LastIndexOf('/') + 1));
        var bundles = new List<byte[]>();
        foreach (var binding in Bindings) {
            string relationshipId; uint nativeId;
            if (binding.Original != null) {
                var original = _source.Sheets[binding.Original.NativeIndex]; relationshipId = original.RelationshipId; nativeId = original.TabId;
            } else {
                bool chartSheet = binding.Part.Kind == ExcelPartKind.Chartsheet;
                int index = 1; string path;
                do { path = directory + (chartSheet ? "chartsheets/sheet" : "worksheets/sheet") + index++ + ".bin"; } while (!paths.Add(path));
                PartNames.Add(binding.Part.Name, path);
                index = 1; do { relationshipId = "rId" + index++; } while (!ids.Add(relationshipId));
                nativeId = tabIds[binding.Part.Name];
                relationships.Root!.Add(new XElement(Relationships + "Relationship", new XAttribute("Id", relationshipId),
                    new XAttribute("Type", chartSheet ? XlsbChartSheetWriter.RelationshipType : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"),
                    new XAttribute("Target", path.Substring(directory.Length))));
                types.Root!.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", "/" + path), new XAttribute("ContentType", chartSheet ? XlsbChartSheetWriter.ContentType : WorksheetType)));
            }
            using var payload = new MemoryStream();
            Put(payload, binding.State); Put(payload, nativeId); Wide(payload, relationshipId); Wide(payload, binding.Name);
            bundles.Add(payload.ToArray());
        }
        foreach (var old in _source.Sheets.Select((sheet, index) => (sheet, index)).Where(item => Map(item.index) < 0)) {
            relationships.Root!.Elements().Where(element => (string?)element.Attribute("Id") == old.sheet.RelationshipId).Remove();
            if (old.sheet.PartName != null) {
                deletions.Add(old.sheet.PartName); deletions.Add(RelationshipPartName(old.sheet.PartName));
                types.Root!.Elements().Where(element => (string?)element.Attribute("PartName") == "/" + old.sheet.PartName).Remove();
            }
        }
        replacements[workbookPartName] = RewriteWorkbook(workbookBytes, bundles, maximumBytes);
        replacements[RelationshipPartName(workbookPartName)] = XmlBytes(relationships);
        replacements["[Content_Types].xml"] = XmlBytes(types);
        if (ExcelPartRef.Workbook(document).FirstPartOfKind(ExcelPartKind.VbaProject) is { Exists: true } macros) {
            bool isReplaced = _source.VbaProjectPartName == null || !document.NativeXlsbPreservation.MatchesCapturedGraph(macros);
            byte[] bytes = isReplaced ? macros.ReadAllBytes() : _source.RelatedParts[_source.VbaProjectPartName!].Bytes;
            byte[] edited = ExcelLegacyVbaHostEditor.Reconcile(bytes, Bindings,
                _source.Sheets.ToDictionary(sheet => sheet.Name, sheet => sheet.IsChartSheet ? sheet.ChartSheet.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetPr").Attribute("codeName")
                    : sheet.Properties?.CodeName, StringComparer.Ordinal),
                document.NativeXlsbPreservation.AllocatedCodeNames, NewCodeNames, isReplaced);
            if (!ReferenceEquals(bytes, edited)) {
                IEnumerable<string?> related = isReplaced ? macros.Parts.Select(static pair => pair.Part.RelationshipType)
                    : _source.RelatedParts[_source.VbaProjectPartName!].Relationships.Values.Select(static relationship => relationship.Type);
                if (related.Any(static type => type?.IndexOf("vbaProjectSignature", StringComparison.OrdinalIgnoreCase) >= 0))
                    throw new NotSupportedException("Native XLSB worksheet host changes cannot invalidate a signed VBA project. Remove its signatures explicitly before editing the worksheet collection.");
                if (isReplaced) ReplacedVbaProject = edited;
                else replacements[_source.VbaProjectPartName!] = edited;
            }
        }
    }

    private byte[] RewriteWorkbook(byte[] original, IReadOnlyList<byte[]> bundles, long maximumBytes) {
        using var input = new MemoryStream(original); var records = XlsbRecordReader.ReadAll(input);
        using var output = new ExcelMemoryLimitStream(maximumBytes);
        bool written = false;
        int bookViews = 0, nameIndex = 0;
        foreach (var record in records) {
            // BOOKVIEWS is optional and precedes the sheet bundles; add it when only the document has a view.
            if (record.Type == 143 && bookViews == 0 && _views.Exists && (_activeTab.HasValue || _firstSheet.HasValue)) {
                XlsbWorkbookViewWriter.Write(output, _views, bundles.Count);
                bookViews++;
            }
            if (record.Type == 156) {
                if (!written) foreach (byte[] bundle in bundles) XlsbRecordWriter.Write(output, 156, bundle);
                written = true; continue;
            }
            byte[] payload = record.Data;
            if (record.Type == 362) {
                payload = (byte[])payload.Clone();
                int count = checked((int)Read(payload, 0));
                if (payload.Length != 4 + checked(count * 12)) throw new InvalidDataException("Invalid XLSB external-sheet table.");
                for (int index = 0; index < count; index++) {
                    int offset = 4 + index * 12; uint book = Read(payload, offset);
                    if (book >= _source.SelfSupportingLinks.Count || !_source.SelfSupportingLinks[(int)book]) continue;
                    int first = unchecked((int)Read(payload, offset + 4)), last = unchecked((int)Read(payload, offset + 8));
                    if (first < 0 || last < 0) continue;
                    if (first >= _source.Sheets.Count || last >= _source.Sheets.Count) throw new InvalidDataException("The XLSB self reference points beyond its sheet collection.");
                    var survivors = Enumerable.Range(Math.Min(first, last), checked(Math.Abs(last - first) + 1)).Where(old => Map(old) >= 0).ToArray();
                    int start = survivors.Length == 0 ? -1 : Map(first <= last ? survivors[0] : survivors[survivors.Length - 1]);
                    int end = survivors.Length == 0 ? -1 : Map(first <= last ? survivors[survivors.Length - 1] : survivors[0]);
                    Put(payload, offset + 4, unchecked((uint)start)); Put(payload, offset + 8, unchecked((uint)end));
                }
            } else if (record.Type == 39) {
                if (Names.Removes(nameIndex++)) continue;
                payload = (byte[])payload.Clone(); uint scope = Read(payload, 5);
                if (scope != uint.MaxValue) {
                    Put(payload, 5, checked((uint)Map(checked((int)scope))));
                }
            } else if (record.Type == 158 && payload.Length >= 29) {
                payload = (byte[])payload.Clone();
                foreach (int offset in new[] { 20, 24 }) Put(payload, offset, checked((uint)Math.Max(0, Map(checked((int)Read(payload, offset))))));
                if (bookViews++ == 0) {
                    if (_firstSheet.HasValue) Put(payload, 20, _firstSheet.Value);
                    if (_activeTab.HasValue) Put(payload, 24, _activeTab.Value);
                }
            }
            if (record.Type == 39 && References.HasMoves) payload = XlsbFormulaRecordRebinder.Rebind(record.Type, payload, References);
            XlsbRecordWriter.Write(output, record.Type, payload);
        }
        if (!written) throw new InvalidDataException("The source XLSB workbook has no sheet bundle records.");
        return output.ToArray();
    }

    internal static string RelationshipPartName(string path) {
        int separator = path.LastIndexOf('/'); return path.Substring(0, separator + 1) + "_rels/" + path.Substring(separator + 1) + ".rels";
    }
    private static byte[] XmlBytes(XDocument document) { using var stream = new MemoryStream(); document.Save(stream); return stream.ToArray(); }
    private static uint Read(byte[] payload, int offset) {
        if (offset < 0 || offset > payload.Length - 4) throw new InvalidDataException("A native XLSB binding is truncated.");
        return (uint)(payload[offset] | payload[offset + 1] << 8 | payload[offset + 2] << 16 | payload[offset + 3] << 24);
    }
    private static void Put(byte[] payload, int offset, uint value) { for (int index = 0; index < 4; index++) payload[offset + index] = (byte)(value >> (index * 8)); }
    private static void Put(Stream output, uint value) { for (int index = 0; index < 4; index++) output.WriteByte((byte)(value >> (index * 8))); }
    private static void Wide(Stream output, string value) { Put(output, checked((uint)value.Length)); byte[] bytes = Encoding.Unicode.GetBytes(value); output.Write(bytes, 0, bytes.Length); }
}
