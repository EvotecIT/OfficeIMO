using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>The bound worksheet part, without flushing pending package edits or binding a deferred sheet.</summary>
        internal ExcelPartRef DeferredMetadataWorksheetPartRef => ExcelPartRef.FromSdk(DeferredMetadataWorksheetPart);

        /// <summary>The targets of the package's root relationships, without exposing the package to callers.</summary>
        internal IEnumerable<ExcelPartRef> ReadSheetPackageRootParts() =>
            _spreadSheetDocument.Parts.Select(pair => ExcelPartRef.FromSdk(pair.OpenXmlPart)).ToList();
    }

    public partial class ExcelDocument {
        /// <summary>The package's title, creator, subject and keywords, as its core properties hold them.</summary>
        internal (string? Title, string? Creator, string? Subject, string? Keywords) ReadInspectedPackageProperties() {
            var properties = _spreadSheetDocument.PackageProperties;
            return (properties.Title, properties.Creator, properties.Subject, properties.Keywords);
        }

        /// <summary>The targets of the package's root relationships, without exposing the package to callers.</summary>
        internal IEnumerable<ExcelPartRef> ReadInspectedPackageRootParts() =>
            _spreadSheetDocument.Parts.Select(pair => ExcelPartRef.FromSdk(pair.OpenXmlPart)).ToList();

        private static bool IsHiddenSheet(DocumentFormat.OpenXml.Spreadsheet.Sheet sheet) => IsHiddenSheet(OfficeIMO.OpenXml.Internal.OfficeXmlNode.FromSdk(sheet));
    }
}

namespace OfficeIMO.Excel.OpenXml {
    internal readonly partial struct ExcelPartRef {
        /// <summary>The package's limit on characters in one part, or 0 for none.</summary>
        internal long MaxCharactersInPart => _part?.OpenXmlPackage.MaxCharactersInPart ?? 0;

        /// <summary>The name of the part's class in the package API, which feature reports show for parts they don't model.</summary>
        internal string PartTypeName => _part?.GetType().Name ?? string.Empty;
    }
}
