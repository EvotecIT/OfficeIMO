using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Xlsb.Package;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Copies a part and the parts it uses into a generated package with their content types and relationship ids. Only
    /// listed relationship types are followed, so content whose XLSB form differs from XLSX is refused.
    /// </summary>
    internal sealed class XlsbPartGraphCopier {
        private readonly XlsbWorksheetPackageParts _parts;
        private readonly HashSet<string> _internalTypes;
        private readonly HashSet<string> _externalTypes;
        private readonly string _content;
        private readonly string _location;
        private readonly bool _asStored;
        private readonly Dictionary<ExcelPartRef, string> _copied = new Dictionary<ExcelPartRef, string>();

        /// <param name="parts">Receives the copied parts and names them.</param>
        /// <param name="internalTypes">The transitional relationship types that may link a part to another part.</param>
        /// <param name="externalTypes">The transitional relationship types that may link a part to an external target.</param>
        /// <param name="content">What the graph holds, for messages.</param>
        /// <param name="location">Where the graph belongs, for messages; empty for the workbook.</param>
        /// <param name="asStored">Copies the stored bytes and names. Otherwise XML is written from its loaded markup.</param>
        internal XlsbPartGraphCopier(XlsbWorksheetPackageParts parts, HashSet<string> internalTypes, HashSet<string> externalTypes,
            string content, string location, bool asStored = false) {
            _parts = parts;
            _internalTypes = internalTypes;
            _externalTypes = externalTypes;
            _content = content;
            _location = location;
            _asStored = asStored;
        }

        /// <summary>Content to write for the copied part itself in place of its own.</summary>
        internal byte[]? RootContent { get; init; }

        /// <summary>Copies <paramref name="part"/> with everything it relates to and returns its name in the generated package.</summary>
        internal string Copy(ExcelPartRef part) => Copy(part, 0);

        private string Copy(ExcelPartRef part, int depth) {
            if (_copied.TryGetValue(part, out string? existing)) return existing;
            if (depth >= 128) throw new InvalidDataException("XLSB part relationships exceed 128 levels.");
            string partName = string.Empty;
            // A part the package was loaded with keeps its name, and whatever it already relates to stays valid.
            bool loaded = _parts.Source?.TryGetSourceName(part, out partName) == true;
            if (!loaded) {
                partName = _asStored && _parts.Names.TryReserve(part.Name)
                    ? part.Name.TrimStart('/')
                    : _parts.Names.Next(NamePrefix(part.Name, out string extension), extension);
            }
            _copied.Add(part, partName);
            byte[]? unedited = loaded ? _parts.Source!.UneditedContent(part, partName) : null;
            var generated = new XlsbGeneratedPart(partName, part.ContentType, (depth == 0 ? RootContent : null) ?? unedited ?? (_asStored ? part.ReadAllBytes() : ReadContent(part)));
            foreach ((string relationshipId, ExcelPartRef child) in part.Parts) {
                string? childType = child.NormalizedRelationshipType;
                if (childType == null || !_internalTypes.Contains(childType) && _parts.Source?.TryGetSourceName(child, out _) != true) {
                    throw new NotSupportedException($"Native XLSB generation does not support {_content} content related as '{child.RelationshipType}'{_location}.");
                }
                generated.Relationships.Add(new XlsbPackageRelationship(relationshipId, childType,
                    XlsbWorksheetPackageParts.RelativeTarget(partName, Copy(child, depth + 1)), isExternal: false));
            }
            foreach (var (relationshipId, type, target, external) in part.ReferenceRelationships()) {
                if (!external && !loaded && !XlsbPackageRelationship.IsPlace(target)) {
                    throw new NotSupportedException($"Native XLSB generation does not support an internal {_content} hyperlink relationship{_location}.");
                }
                string normalized = OfficeXmlNamespaces.NormalizeRelationshipType(type);
                if (!_externalTypes.Contains(normalized) && !loaded) {
                    throw new NotSupportedException($"Native XLSB generation does not support external {_content} content related as '{type}'{_location}.");
                }
                generated.Relationships.Add(new XlsbPackageRelationship(relationshipId, normalized, target, isExternal: external));
            }
            if (part.HasDataPartReferences) {
                throw new NotSupportedException($"Native XLSB generation does not support media data references in the {_content}{_location}.");
            }
            _parts.AddPart(generated);
            return partName;
        }

        /// <summary>The source part name without its trailing number, so generated names follow the usual xl/charts/chartN.xml layout.</summary>
        private static string NamePrefix(string uri, out string extension) {
            string name = uri.TrimStart('/');
            int slash = name.LastIndexOf('/');
            string folder = slash < 0 ? string.Empty : name.Substring(0, slash + 1);
            string file = name.Substring(slash + 1);
            int dot = file.LastIndexOf('.');
            extension = dot < 0 ? string.Empty : file.Substring(dot);
            string stem = dot < 0 ? file : file.Substring(0, dot);
            int end = stem.Length;
            while (end > 0 && char.IsDigit(stem[end - 1])) end--;
            return folder + stem.Substring(0, end);
        }

        // XML parts are serialized from their loaded DOM so unsaved edits are written; other parts are copied as stored. VML is
        // among the latter: Excel accepts drawings that are not well-formed XML.
        internal static byte[] ReadContent(ExcelPartRef part) {
            if (part.Kind is not (ExcelPartKind.Image or ExcelPartKind.EmbeddedPackage or ExcelPartKind.VmlDrawing) && part.Root is { Exists: true } root) {
                using var xml = new MemoryStream();
                using (var writer = System.Xml.XmlWriter.Create(xml, new System.Xml.XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false })) {
                    ExcelPartRef.WriteMarkup(root, writer);
                }
                return xml.ToArray();
            }
            return part.ReadAllBytes();
        }
    }
}
