using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument : IDisposable, IAsyncDisposable {

        private sealed class PackagePropertiesSnapshot {
            private readonly string? _title;
            private readonly string? _creator;
            private readonly string? _subject;
            private readonly string? _category;
            private readonly string? _description;
            private readonly string? _keywords;
            private readonly string? _lastModifiedBy;
            private readonly string? _version;
            private readonly DateTime? _created;
            private readonly DateTime? _modified;
            private readonly DateTime? _lastPrinted;

            private PackagePropertiesSnapshot(
                string? title,
                string? creator,
                string? subject,
                string? category,
                string? description,
                string? keywords,
                string? lastModifiedBy,
                string? version,
                DateTime? created,
                DateTime? modified,
                DateTime? lastPrinted) {
                _title = title;
                _creator = creator;
                _subject = subject;
                _category = category;
                _description = description;
                _keywords = keywords;
                _lastModifiedBy = lastModifiedBy;
                _version = version;
                _created = created;
                _modified = modified;
                _lastPrinted = lastPrinted;
            }

            public static PackagePropertiesSnapshot Capture(ExcelDocument document) {
                try {
                    var props = document.Properties;
                    return new PackagePropertiesSnapshot(
                        props.Title,
                        props.Author,
                        props.Subject,
                        props.Category,
                        props.Description,
                        props.Keywords,
                        props.LastModifiedBy,
                        props.Version,
                        props.Created?.UtcDateTime,
                        props.Modified?.UtcDateTime,
                        props.LastPrinted?.UtcDateTime);
                } catch {
                    return new PackagePropertiesSnapshot(null, null, null, null, null, null, null, null, null, null, null);
                }
            }

            public void ApplyTo(string packagePath) {
                if (string.IsNullOrWhiteSpace(packagePath) || !File.Exists(packagePath)) {
                    return;
                }

                string rewrittenPath = packagePath + ".properties.tmp";
                try {
                    using (var input = new FileStream(packagePath, FileMode.Open, FileAccess.Read, FileShare.Read))
                    using (OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(input, leaveOpen: true))
                    using (var output = new FileStream(rewrittenPath, FileMode.Create, FileAccess.Write, FileShare.None)) {
                        WriteCoreProperties(package);
                        package.Save(output);
                    }
                    File.Copy(rewrittenPath, packagePath, overwrite: true);
                } catch {
                } finally {
                    try { File.Delete(rewrittenPath); } catch { }
                }
            }

            public byte[] ApplyTo(byte[] packageBytes, ExcelSaveOptions? options, bool prepareForEncryption) {
                ArgumentNullException.ThrowIfNull(packageBytes);
                if (packageBytes.Length == 0) return packageBytes;

                try {
                    using var input = new MemoryStream(packageBytes, writable: false);
                    using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(input, leaveOpen: true);
                    WriteCoreProperties(package);

                    using Stream output = CreatePackageSaveScratch("Properties", FileOptions.None, options, prepareForEncryption);
                    package.Save(output);
                    ThrowIfPackageMaterializationExceedsLimit(output.Length, options);
                    output.Position = 0;
                    return ReadPackageBytes(output, options);
                } catch (OfficeLimitExceededException ex) when (IsPackageMaterializationLimitException(ex)) {
                    throw;
                } catch {
                    return packageBytes;
                }
            }

            private void WriteCoreProperties(OfficeOpcEditablePackage package) {
                string? partName = package.GetRelatedPartName(null, OfficeOpcPackage.CorePropertiesRelationshipType);
                OfficeXmlTree core = partName == null ? CreateOwnedCoreProperties(package) : package.GetXml(partName);
                const int cp = OfficeXmlNamespaces.CoreProperties;
                const int dc = OfficeXmlNamespaces.DublinCore;
                const int terms = OfficeXmlNamespaces.DublinCoreTerms;

                SetOwnedCoreProperty(core, dc, "title", _title);
                SetOwnedCoreProperty(core, dc, "creator", _creator);
                SetOwnedCoreProperty(core, dc, "subject", _subject);
                SetOwnedCoreProperty(core, cp, "category", _category);
                SetOwnedCoreProperty(core, dc, "description", _description);
                SetOwnedCoreProperty(core, cp, "keywords", _keywords);
                SetOwnedCoreProperty(core, cp, "lastModifiedBy", _lastModifiedBy);
                SetOwnedCoreProperty(core, cp, "version", _version);
                SetOwnedCoreProperty(core, terms, "created", FormatDate(_created));
                SetOwnedCoreProperty(core, terms, "modified", FormatDate(_modified ?? DateTime.UtcNow));
                SetOwnedCoreProperty(core, cp, "lastPrinted", FormatDate(_lastPrinted));
            }

            private static string? FormatDate(DateTime? value) =>
                value.HasValue ? ExcelCorePropertyStore.FormatPackageDate(value.Value) : null;
        }

        private sealed class SavePayload {
            public SavePayload(byte[] packageBytes, PackagePropertiesSnapshot properties, bool documentClosed, bool applyPackageProperties, bool prepareForEncryption) {
                PackageBytes = packageBytes;
                Properties = properties;
                DocumentClosed = documentClosed;
                ApplyPackageProperties = applyPackageProperties;
                PrepareForEncryption = prepareForEncryption;
            }

            public byte[] PackageBytes { get; }
            public PackagePropertiesSnapshot Properties { get; }
            public bool DocumentClosed { get; }
            public bool ApplyPackageProperties { get; }
            public bool PrepareForEncryption { get; }
        }
    }
}
