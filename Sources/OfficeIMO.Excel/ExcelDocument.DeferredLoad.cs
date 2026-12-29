using System.Diagnostics;
using System.Reflection;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>A sheet entry of a workbook read before its package opens.</summary>
    internal sealed class ExcelDeferredSheet {
        internal ExcelDeferredSheet(string name, uint sheetId, string relationshipId, string partName, bool isWorksheet) {
            Name = name;
            SheetId = sheetId;
            RelationshipId = relationshipId;
            PartName = partName;
            IsWorksheet = isWorksheet;
        }

        internal string Name { get; }
        internal uint SheetId { get; }

        /// <summary>The header rows of the sheet's tables, once read; null when a table could not be read.</summary>
        internal List<(int Row, int First, int Last)>? TableHeaders { get; set; }
        internal bool TableHeadersRead { get; set; }

        /// <summary>True for a sheet a new workbook added and has not saved: its part is still the empty worksheet.</summary>
        internal bool IsNewSheet { get; set; }

        /// <summary>The sheet as formulas read it from the package, while the package is not open.</summary>
        internal ExcelFormulaSheetModel? FormulaModel { get; set; }

        /// <summary>The changes recorded on this sheet while the package is not open, shared by every handle to it.</summary>
        internal ExcelDeferredCellStore? Cells { get; set; }
        internal string RelationshipId { get; set; }
        internal string PartName { get; set; }
        internal bool IsWorksheet { get; }
    }

    /// <summary>What a load reads from a workbook before its package opens.</summary>
    internal sealed class ExcelDeferredWorkbook {
        internal ExcelDeferredWorkbook(string workbookPartName, List<ExcelDeferredSheet> sheets, bool date1904) {
            WorkbookPartName = workbookPartName;
            Sheets = sheets;
            Date1904 = date1904;
        }

        internal bool Date1904 { get; set; }

        internal bool HasCustomProperties { get; set; }

        /// <summary>The closed reader of the loaded package, whose directory the first edit reuses instead of scanning it again.</summary>
        internal OfficeZipPackageReader? Archive { get; set; }

        internal string WorkbookPartName { get; }
        internal List<ExcelDeferredSheet> Sheets { get; }
    }

    /// <summary>
    /// A plain, unsigned Transitional workbook loads without opening its full package. The load reads the workbook's
    /// sheet list with the owned package reader. When something needs the workbook model, the document opens the package
    /// over the same bytes, exactly as the load would have, and works through it from then on. When
    /// <see cref="TrackDeferredPackageOpenings"/> is set, every such opening is recorded in <see cref="DeferredPackageOpenings"/>.
    /// </summary>
    public partial class ExcelDocument {
        private static readonly HashSet<string> WorkbookMainContentTypes = new(StringComparer.OrdinalIgnoreCase) {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
            "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
            "application/vnd.ms-excel.template.macroEnabled.main+xml",
            "application/vnd.ms-excel.addin.macroEnabled.main+xml",
        };
        private const string WorksheetRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "worksheet";
        private const string DigitalSignatureOriginRelationshipType = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
        private const string CustomPropertiesRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "custom-properties";
        private const string ApplicationPropertiesRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "extended-properties";

        // Set while the package has not been opened: what the load read, and how the package opens when it is needed.
        private ExcelDeferredWorkbook? _deferredWorkbook;
        private bool _deferredReadOnly;
        private readonly List<string> _deferredPackageOpenings = new();

        /// <summary>True while the workbook has not opened its package.</summary>
        internal bool IsPackageDeferred => _deferredWorkbook != null;

        /// <summary>
        /// Records why deferred workbooks open their package. Off by default, so normal use captures nothing; tests and
        /// benchmarks turn it on to check which members need the workbook model.
        /// </summary>
        internal static bool TrackDeferredPackageOpenings;

        /// <summary>
        /// Why the workbook opened its full package after a load that did not need it, while
        /// <see cref="TrackDeferredPackageOpenings"/> is set: one entry per opening, naming the member that needed the
        /// workbook model. Empty while the workbook works from the bytes it loaded.
        /// </summary>
        internal IReadOnlyList<string> DeferredPackageOpenings => _deferredPackageOpenings;

        internal void ThrowIfDisposed() {
            if (_disposed) throw new ObjectDisposedException(nameof(ExcelDocument));
        }

        // Members that only route a package request: the accessors that open the package and the gate they run under.
        private static readonly HashSet<string> PackageRoutingMembers = new(StringComparer.Ordinal) {
            nameof(DescribePackageCaller), nameof(OpenDeferredPackage), nameof(OpenDeferredPackageGated),
            nameof(OpenDeferredPackageLocked), nameof(WithDeferredOpenGate), "BindDeferredSheet", nameof(BindDeferredSheets),
        };

        private static readonly string PartAccessorType = typeof(OpenXml.ExcelPartRef).FullName!;
        private static readonly string ExcelAssemblyPrefix = typeof(ExcelDocument).Assembly.GetName().Name + ",";
        private static readonly char[] TypeNameArguments = { '`', '[' };

        // Diagnostics only: names the first method of this assembly, past the property and part accessors and the routing
        // above, that needed the package. Frames are read one at a time and the walk stops at the first match, so no trace text
        // is built. A trimmed or NativeAOT image may describe its frames with less detail.
        private static string DescribePackageCaller() {
            try {
                var trace = new StackTrace(1, false);
                for (int index = 0; index < trace.FrameCount; index++) {
                    if (trace.GetFrame(index) is not { } frame || !TryReadExcelFrame(frame, out string type, out string method)
                        || method.StartsWith("get_", StringComparison.Ordinal) || type == PartAccessorType
                        || method.IndexOf('<') >= 0 || type.IndexOf('<') >= 0 || PackageRoutingMembers.Contains(method)) {
                        continue;
                    }
                    int arity = type.IndexOfAny(TypeNameArguments);
                    if (arity >= 0) type = type.Substring(0, arity);
                    return type.Substring(Math.Max(type.LastIndexOf('.'), type.LastIndexOf('+')) + 1) + "." + method;
                }
            } catch (Exception exception) when (exception is not OutOfMemoryException) {
            }
            return "Package needed";
        }

        // Reads the declaring type and name of a frame's method when it belongs to this assembly.
        private static bool TryReadExcelFrame(StackFrame frame, out string type, out string method) {
#if NET9_0_OR_GREATER
            if (DiagnosticMethodInfo.Create(frame) is { DeclaringTypeName: { } declaringType } info
                && info.DeclaringAssemblyName is { } assembly && assembly.StartsWith(ExcelAssemblyPrefix, StringComparison.Ordinal)) {
                type = declaringType;
                method = info.Name;
                return true;
            }
#else
            if (frame.GetMethod() is { DeclaringType: { } declaringType } info && declaringType.Assembly == typeof(ExcelDocument).Assembly) {
                type = declaringType.FullName ?? declaringType.Name;
                method = info.Name;
                return true;
            }
#endif
            type = method = string.Empty;
            return false;
        }

        /// <summary>The sheets of a deferred workbook, as the opened package would hand them out: worksheets only.</summary>
        private List<ExcelSheet> MaterializeDeferredSheets(ExcelDeferredWorkbook deferred) {
            var sheets = new List<ExcelSheet>(deferred.Sheets.Count);
            foreach (ExcelDeferredSheet entry in deferred.Sheets) {
                if (entry.IsWorksheet) sheets.Add(new ExcelSheet(this, entry));
            }
            return sheets;
        }

        private void UpdateDeferredSheetIdCache(ExcelDeferredWorkbook deferred) {
            id.Clear();
            id.Add(0);
            var seen = new HashSet<uint> { 0 };
            foreach (ExcelDeferredSheet entry in deferred.Sheets) {
                if (seen.Add(entry.SheetId)) id.Add(entry.SheetId);
            }
        }

        /// <summary>
        /// Reads the workbook of a plain, unsigned Transitional package whose every sheet entry reaches a part, or
        /// returns null for the load to open the package as before.
        /// </summary>
        internal static ExcelDeferredWorkbook? TryReadDeferredWorkbook(byte[] bytes) {
            using var source = new MemoryStream(bytes, 0, bytes.Length, writable: false, publiclyVisible: true);
            return TryReadDeferredWorkbook(source);
        }

        /// <summary>Reads the sheets of the package <paramref name="source"/> holds from its position, and leaves the stream open.</summary>
        private static ExcelDeferredWorkbook? TryReadDeferredWorkbook(Stream source) {
            try {
                using OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true);
                foreach (OfficeOpcRelationship relationship in package.GetRelationships(null)) {
                    if (string.Equals(relationship.Type, DigitalSignatureOriginRelationshipType, StringComparison.Ordinal)) {
                        return null;
                    }
                }
                string? main = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType);
                if (main == null || !package.PartExists(main) || package.GetContentType(main) is not { } mainType
                    || !WorkbookMainContentTypes.Contains(mainType)) {
                    return null;
                }
                // Signature metadata in the application properties needs the save's signature policy, which the package model applies.
                string? application = package.GetRelatedPartName(null, ApplicationPropertiesRelationshipType);
                if (application != null && package.PartExists(application) && HasDigitalSignatureFlag(package, application)) return null;
                ExcelDeferredWorkbook? workbook = ReadDeferredSheets(package, main);
                if (workbook != null) {
                    string? customProperties = package.GetRelatedPartName(null, CustomPropertiesRelationshipType);
                    workbook.Archive = package.Archive;
                    workbook.HasCustomProperties = customProperties != null && package.PartExists(customProperties);
                }
                return workbook;
            } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException
                or ArgumentException or FormatException or NotSupportedException or InvalidOperationException or OverflowException) {
                return null;
            }
        }

        private static bool HasDigitalSignatureFlag(OfficeOpcPackage package, string application) {
            OfficeXmlPullReader reader = package.OpenXml(application, out OfficePooledBytes content, processMarkupCompatibility: false);
            using (content) {
                while (reader.Read()) {
                    if (reader.NodeKind == OfficeXmlNodeKind.StartElement && reader.Depth == 2
                        && reader.IsElement(OfficeXmlNamespaces.ExtendedProperties, "DigSig")) {
                        return true;
                    }
                }
            }
            return false;
        }

        // These reads leave markup compatibility as written, without processing mc:AlternateContent or ignorable content.
        private static ExcelDeferredWorkbook? ReadDeferredSheets(OfficeOpcPackage package, string main) {
            var sheets = new List<ExcelDeferredSheet>();
            OfficeXmlPullReader reader = package.OpenXml(main, out OfficePooledBytes content, processMarkupCompatibility: false);
            using (content) {
                bool root = false, inSheets = false, sheetsSeen = false, propertiesSeen = false, date1904 = false;
                while (reader.Read()) {
                    if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                    if (reader.Depth == 1) {
                        // Strict markup opens the package, which maps it.
                        if (!reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "workbook")
                            || reader.ElementUriId != OfficeXmlNamespaces.TransitionalUriId(OfficeXmlNamespaces.SpreadsheetML)) {
                            return null;
                        }
                        root = true;
                        continue;
                    }
                    if (reader.Depth == 2 && !propertiesSeen && reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "workbookPr")) {
                        // The date system comes from the first workbook properties element.
                        propertiesSeen = true;
                        if (reader.TryGetAttribute(OfficeXmlNamespaces.None, "date1904", out string date1904Text)) {
                            if (date1904Text is "1" or "true") date1904 = true;
                            else if (date1904Text is not ("0" or "false")) return null;
                        }
                    }
                    if (reader.Depth == 2) {
                        // Only the first sheet list under the root counts.
                        inSheets = !sheetsSeen && reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "sheets");
                        sheetsSeen |= inSheets;
                        continue;
                    }
                    if (reader.Depth != 3 || !inSheets || !reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "sheet")) continue;
                    if (!reader.TryGetAttribute(OfficeXmlNamespaces.None, "name", out string name) || name.Length == 0
                        || !reader.TryGetAttribute(OfficeXmlNamespaces.None, "sheetId", out string sheetIdText)
                        || !uint.TryParse(sheetIdText, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out uint sheetId)
                        || !reader.TryGetAttribute(OfficeXmlNamespaces.Relationships, "id", out string id)) {
                        return null;
                    }
                    // Each entry's relationship must resolve to an internal part; one that doesn't leaves the workbook to the model.
                    OfficeOpcRelationship? relationship = package.FindRelationship(main, id);
                    if (relationship == null || relationship.IsExternal || relationship.TargetPartName is not { } target
                        || !package.PartExists(target)) {
                        return null;
                    }
                    // A part's kind comes from the relationship that reaches it.
                    bool isWorksheet = string.Equals(relationship.Type, WorksheetRelationshipType, StringComparison.Ordinal);
                    sheets.Add(new ExcelDeferredSheet(name, sheetId, id, target, isWorksheet));
                }
                return root ? new ExcelDeferredWorkbook(main, sheets, date1904) : null;
            }
        }
    }
}
