using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel {
    /// <summary>
    /// The workbook parts with rich values: newer errors, pictures in cells, linked data types and the parts they use. They are
    /// the same XML parts in .xlsx and .xlsb files; only the cell metadata that names a rich value differs.
    /// </summary>
    internal sealed class RichValueParts {
        private const string Office2017 = "http://schemas.microsoft.com/office/2017/06/relationships/";
        internal const string DisplayTypes = Office2017 + "rdRichValueTypes";
        internal static readonly string Values = ExcelPackagePartTypes.Get(ExcelPartKind.RichValues).RelationshipType;
        internal static readonly string Structures = ExcelPackagePartTypes.Get(ExcelPartKind.RichValueStructures).RelationshipType;

        // MS-XLSX 2.1.10 to 2.1.16, 2.1.20 and 2.1.21.
        private static readonly HashSet<string> RelationshipTypes = new(StringComparer.Ordinal) {
            Values, Structures, DisplayTypes, Office2017 + "rdArray", Office2017 + "richStyles",
            Office2017 + "rdSupportingPropertyBag", Office2017 + "rdSupportingPropertyBagStructure",
            "http://schemas.microsoft.com/office/2020/07/relationships/rdRichValueWebImage",
            "http://schemas.microsoft.com/office/2022/10/relationships/richValueRel"
        };

        /// <summary>What a rich value part may link to: the pictures shown in cells and the addresses of web pictures.</summary>
        internal static readonly HashSet<string> InternalLinks = new(StringComparer.Ordinal) { OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image" };
        internal static readonly HashSet<string> ExternalLinks = new(InternalLinks, StringComparer.Ordinal) { OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "hyperlink" };

        private RichValueParts(IEnumerable<ExcelPartRef> written, IEnumerable<(string Id, ExcelPartRef Part)>? copied) {
            Written = new HashSet<ExcelPartRef>(written);
            IsCarried = copied != null;
            Copied = copied?.ToArray() ?? Array.Empty<(string, ExcelPartRef)>();
        }

        /// <summary>The workbook parts an .xlsb file keeps, the cell metadata included. The others are content it can't hold.</summary>
        internal HashSet<ExcelPartRef> Written { get; }

        /// <summary>Whether the parts are copied as they are. Otherwise the workbook has nothing but errors, which are written one by one.</summary>
        internal bool IsCarried { get; }

        /// <summary>The parts to copy when <see cref="IsCarried"/>, with their relationship ids.</summary>
        internal IReadOnlyList<(string Id, ExcelPartRef Part)> Copied { get; }

        internal static bool IsRichValuePart(string? relationshipType) => relationshipType != null && RelationshipTypes.Contains(relationshipType);

        /// <summary>Whether rich values with these parts and structures are only errors such as #SPILL!, which hold all there is to them.</summary>
        internal static bool HoldOnlyErrors(IEnumerable<string?> relationshipTypes, OfficeXmlNode structures) =>
            relationshipTypes.All(static type => type == Values || type == Structures || type == DisplayTypes) && RichValueErrorLookup.AreErrors(structures);

        internal static RichValueParts Find(ExcelPartRef workbook) {
            (string Id, ExcelPartRef Part)[] parts = workbook.Parts.Where(static pair => IsRichValuePart(pair.Part.NormalizedRelationshipType))
                .Select(static pair => (pair.Id, pair.Part)).ToArray();
            ExcelPartRef metadata = workbook.FirstPartOfKind(ExcelPartKind.CellMetadata);
            var errors = new RichValueParts(RichValueErrorLookup.HoldsOnlyErrors(workbook)
                ? workbook.Parts.Select(static pair => pair.Part).Where(RichValueErrorLookup.IsErrorPart) : Array.Empty<ExcelPartRef>(), copied: null);
            if (parts.Length == 0 || errors.Written.Count != 0 && parts.All(pair => errors.Written.Contains(pair.Part))) return errors;
            if (!parts.All(static pair => CanCopy(pair.Part)) || !RichValueErrorLookup.AreIntact(workbook)) return errors;

            IEnumerable<ExcelPartRef> written = parts.Select(static pair => pair.Part);
            if (metadata.Exists && RichValueErrorLookup.NamesOnlyRichValues(metadata.Root)) written = written.Append(metadata);
            // Without values, such as after the only picture was removed, the other parts describe nothing.
            return new RichValueParts(written, workbook.FirstPartOfKind(ExcelPartKind.RichValues).Exists ? parts : Array.Empty<(string, ExcelPartRef)>());
        }

        private static bool CanCopy(ExcelPartRef part) => !part.HasDataPartReferences
            && part.Parts.All(static child => InternalLinks.Contains(child.Part.NormalizedRelationshipType ?? string.Empty) && !child.Part.Parts.Any())
            && part.ReferenceRelationships().All(static link => link.External && ExternalLinks.Contains(OfficeXmlNamespaces.NormalizeRelationshipType(link.Type)));

        /// <summary>Whether a loaded part links only to what <see cref="Find"/> accepts for a document.</summary>
        internal static bool CanCopy(XlsbWorkbook workbook, string partName) => workbook.RelatedParts[partName].Relationships.Values.All(link =>
            (link.IsExternal ? ExternalLinks : InternalLinks).Contains(link.Type)
            && (link.IsExternal || workbook.RelatedParts[Xlsb.Package.XlsbPackagePartReader.ResolveTarget(partName, link.Target)].Relationships.Count == 0));
    }
}
