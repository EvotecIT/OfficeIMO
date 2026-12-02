using DocumentFormat.OpenXml.Packaging;

namespace OfficeIMO.Excel {
    /// <summary>Package-level state of the open SDK package: core properties, signatures and the extended properties part.</summary>
    public partial class ExcelDocument {
        private SpreadsheetDocument PackageForProperties =>
            _spreadSheetDocument ?? throw new ObjectDisposedException(nameof(ExcelDocument));

        /// <summary>Makes the package create its core properties, which a package without them does on first access.</summary>
        internal void TouchMaterializedPackageProperties() => GC.KeepAlive(PackageForProperties.PackageProperties);

        /// <summary>Reads a text core property by its element name.</summary>
        internal string? ReadMaterializedCoreText(string name) {
            var properties = PackageForProperties.PackageProperties;
            return name switch {
                "creator" => properties.Creator,
                "title" => properties.Title,
                "description" => properties.Description,
                "category" => properties.Category,
                "keywords" => properties.Keywords,
                "subject" => properties.Subject,
                "revision" => properties.Revision,
                "lastModifiedBy" => properties.LastModifiedBy,
                "version" => properties.Version,
                _ => throw new ArgumentOutOfRangeException(nameof(name), name, "Unknown text core property.")
            };
        }

        /// <summary>Writes a text core property by its element name.</summary>
        internal void WriteMaterializedCoreText(string name, string? value) {
            var properties = PackageForProperties.PackageProperties;
            switch (name) {
                case "creator": properties.Creator = value; break;
                case "title": properties.Title = value; break;
                case "description": properties.Description = value; break;
                case "category": properties.Category = value; break;
                case "keywords": properties.Keywords = value; break;
                case "subject": properties.Subject = value; break;
                case "revision": properties.Revision = value; break;
                case "lastModifiedBy": properties.LastModifiedBy = value; break;
                case "version": properties.Version = value; break;
                default: throw new ArgumentOutOfRangeException(nameof(name), name, "Unknown text core property.");
            }
        }

        /// <summary>Reads a date core property by its element name.</summary>
        internal DateTime? ReadMaterializedCoreDate(string name) {
            var properties = PackageForProperties.PackageProperties;
            return name switch {
                "created" => properties.Created,
                "modified" => properties.Modified,
                "lastPrinted" => properties.LastPrinted,
                _ => throw new ArgumentOutOfRangeException(nameof(name), name, "Unknown date core property.")
            };
        }

        /// <summary>Writes a date core property by its element name.</summary>
        internal void WriteMaterializedCoreDate(string name, DateTime? value) {
            var properties = PackageForProperties.PackageProperties;
            switch (name) {
                case "created": properties.Created = value; break;
                case "modified": properties.Modified = value; break;
                case "lastPrinted": properties.LastPrinted = value; break;
                default: throw new ArgumentOutOfRangeException(nameof(name), name, "Unknown date core property.");
            }
        }
    }
}

namespace OfficeIMO.Excel.Utilities {
    internal static partial class ExcelPackageUtilities {
        // The reader reports an unreadable container with the packaging exception callers already catch.
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        internal static Exception UnreadablePackageContainer() => new System.IO.FileFormatException("File contains corrupted data.");
    }
}
