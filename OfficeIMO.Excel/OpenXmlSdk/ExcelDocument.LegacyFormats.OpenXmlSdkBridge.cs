using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;

namespace OfficeIMO.Excel {
    // Package-level members for legacy XLS and XLSB projection, payload inspection and column geometry.
    public partial class ExcelDocument {
        private OfficeVbaProjectInfo? InspectMaterializedVbaProjectMetadata() =>
            WorkbookPartRoot?.VbaProjectPart is { } part ? OfficeOpenXmlPackagePayload.CreateVbaDescriptor(part) : null;

        private OfficeEmbeddedPayloadInspection InspectMaterializedEmbeddedPayloads(OfficeEmbeddedPayloadInspectionOptions? options,
            CancellationToken cancellationToken, Action<Action> executeRead) =>
            OfficeOpenXmlPackagePayload.Inspect(_spreadSheetDocument, options, cancellationToken, executeRead);

        private Stream OpenMaterializedEmbeddedPayload(string id, long maximumBytes, CancellationToken cancellationToken) =>
            OfficeOpenXmlPackagePayload.OpenDetached(_spreadSheetDocument, id, maximumBytes, cancellationToken);

        /// <summary>The core properties XML of the materialized package and its timestamps at full precision.</summary>
        private (string Xml, DateTime? Created, DateTime? Modified, DateTime? LastPrinted) ReadMaterializedCorePropertiesSnapshot() {
            var properties = _spreadSheetDocument.PackageProperties;
            return (CreateCorePropertiesXml(_spreadSheetDocument), properties.Created, properties.Modified, properties.LastPrinted);
        }

        /// <summary>The package's application or custom properties part, added empty when there is none.</summary>
        internal ExcelPartRef GetOrAddMaterializedPropertiesPart(ExcelPartKind kind) {
            SpreadsheetDocument package = _spreadSheetDocument;
            return kind switch {
                ExcelPartKind.ApplicationProperties => ExcelPartRef.FromSdk(package.ExtendedFilePropertiesPart ?? package.AddExtendedFilePropertiesPart()),
                ExcelPartKind.CustomProperties => ExcelPartRef.FromSdk(package.CustomFilePropertiesPart ?? package.AddCustomFilePropertiesPart()),
                _ => throw new ArgumentOutOfRangeException(nameof(kind))
            };
        }

        /// <summary>Whether an exception is the package layer rejecting a part.</summary>
        internal static bool IsMaterializedPackageException(Exception exception) => exception is OpenXmlPackageException;

        /// <summary>Sets a text core property by its element name in the core properties part.</summary>
        internal void SetMaterializedCoreProperty(string elementName, string value) {
            var properties = _spreadSheetDocument.PackageProperties;
            switch (elementName) {
                case "title": properties.Title = value; break;
                case "subject": properties.Subject = value; break;
                case "creator": properties.Creator = value; break;
                case "description": properties.Description = value; break;
                case "identifier": properties.Identifier = value; break;
                case "language": properties.Language = value; break;
                case "keywords": properties.Keywords = value; break;
                case "lastModifiedBy": properties.LastModifiedBy = value; break;
                case "revision": properties.Revision = value; break;
                case "category": properties.Category = value; break;
                case "version": properties.Version = value; break;
                case "contentStatus": properties.ContentStatus = value; break;
                default: throw new ArgumentOutOfRangeException(nameof(elementName));
            }
        }

        /// <summary>Sets a date core property by its element name; null writes the current value back.</summary>
        internal void SetMaterializedCoreDate(string elementName, DateTime? value) {
            var properties = _spreadSheetDocument.PackageProperties;
            switch (elementName) {
                case "created": properties.Created = value ?? properties.Created; break;
                case "modified": properties.Modified = value ?? properties.Modified; break;
                case "lastPrinted": properties.LastPrinted = value ?? properties.LastPrinted; break;
                default: throw new ArgumentOutOfRangeException(nameof(elementName));
            }
        }
    }
}

namespace OfficeIMO.Excel.OpenXml {
    internal readonly partial struct ExcelPartRef {
        /// <summary>Adds an empty external workbook link part related to this part.</summary>
        internal ExcelPartRef AddExternalWorkbookPart() => new(_part!.AddNewPart<ExternalWorkbookPart>());

        /// <summary>Adds an external relationship of the given type and returns its new id.</summary>
        internal string AddExternalReference(string relationshipType, Uri target) =>
            _part!.AddExternalRelationship(relationshipType, target).Id;
    }
}
