using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    // Embedded payloads, the VBA project and hidden package data, read and edited through the workbook's own package.
    public partial class ExcelDocument {
        private const string RelationshipsNamespaceUri = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string VbaSignatureMarker = "vbaProjectSignature";

        /// <summary>A part one relationship reaches, with the part that holds the relationship (null for the package).</summary>
        private readonly struct PackagePartEdge {
            internal PackagePartEdge(string? owner, string relationshipId, ExcelPackagePart part) {
                Owner = owner;
                RelationshipId = relationshipId;
                Part = part;
            }

            internal string? Owner { get; }
            internal string RelationshipId { get; }
            internal ExcelPackagePart Part { get; }
        }

        /// <summary>Every part relationship in the package, breadth first from the package; a shared part appears once per owner.</summary>
        private static IEnumerable<PackagePartEdge> EnumeratePackageParts(ExcelPackage package) {
            var visited = new HashSet<ExcelPackagePart>(OfficeReferenceEqualityComparer<ExcelPackagePart>.Instance);
            var queue = new Queue<ExcelPackagePart?>();
            queue.Enqueue(null);
            while (queue.Count > 0) {
                ExcelPackagePart? owner = queue.Dequeue();
                ExcelPartKind ownerKind = owner == null ? ExcelPartKind.Other : package.KindOf(owner);
                foreach ((string id, ExcelPackagePart part) in package.RelatedParts(owner?.Name, ownerKind).ToList()) {
                    yield return new PackagePartEdge(owner?.Name, id, part);
                    if (visited.Add(part)) queue.Enqueue(part);
                }
            }
        }

        // ---- Embedded payloads ------------------------------------------------------------------------------------

        private sealed class PayloadHandle {
            internal PayloadHandle(PackagePartEdge edge, OfficeEmbeddedPayloadKind kind) {
                Edge = edge;
                Kind = kind;
            }

            internal PackagePartEdge Edge { get; }
            internal OfficeEmbeddedPayloadKind Kind { get; }
            internal string OwnerPartUri => Edge.Owner ?? "/";
            internal string Id => OwnerPartUri + "#" + Edge.RelationshipId;
        }

        private IReadOnlyList<PayloadHandle> FindEmbeddedPayloadHandles() {
            ExcelPackage package = Package;
            var result = new List<PayloadHandle>();
            foreach (PackagePartEdge edge in EnumeratePackageParts(package)) {
                if (TryClassifyPayload(package, edge.Part, out OfficeEmbeddedPayloadKind kind)) result.Add(new PayloadHandle(edge, kind));
            }
            return result
                .OrderBy(static handle => handle.OwnerPartUri, StringComparer.OrdinalIgnoreCase)
                .ThenBy(static handle => handle.Edge.RelationshipId, StringComparer.Ordinal)
                .ToArray();
        }

        private PayloadHandle FindEmbeddedPayloadHandle(string id) {
            ArgumentException.ThrowIfNullOrWhiteSpace(id);
            return FindEmbeddedPayloadHandles().FirstOrDefault(handle => string.Equals(handle.Id, id, StringComparison.Ordinal))
                ?? throw new KeyNotFoundException($"Embedded package payload '{id}' was not found.");
        }

        private static bool TryClassifyPayload(ExcelPackage package, ExcelPackagePart part, out OfficeEmbeddedPayloadKind kind) {
            string uri = part.Name;
            string contentType = package.ContentTypeOf(part) ?? string.Empty;
            ExcelPartKind partKind = package.KindOf(part);
            if (partKind == ExcelPartKind.EmbeddedPackage) {
                kind = OfficeEmbeddedPayloadKind.EmbeddedPackage;
                return true;
            }
            if (partKind == ExcelPartKind.EmbeddedObject || contentType.IndexOf("oleObject", StringComparison.OrdinalIgnoreCase) >= 0) {
                kind = OfficeEmbeddedPayloadKind.OleObject;
                return true;
            }
            if (uri.IndexOf("/activeX/", StringComparison.OrdinalIgnoreCase) >= 0
                || contentType.IndexOf("activeX", StringComparison.OrdinalIgnoreCase) >= 0) {
                kind = OfficeEmbeddedPayloadKind.ActiveX;
                return true;
            }
            if (uri.IndexOf("/embeddings/", StringComparison.OrdinalIgnoreCase) >= 0) {
                kind = OfficeEmbeddedPayloadKind.Other;
                return true;
            }
            kind = default;
            return false;
        }

        private OfficeEmbeddedPayloadInfo CreatePayloadInfo(PayloadHandle handle, bool includeSha256, bool readLength) {
            ExcelPackage package = Package;
            ExcelPackagePart part = handle.Edge.Part;
            long length = -1;
            string? sha256 = null;
            if (readLength || includeSha256) {
                byte[] bytes = package.ReadBytes(part);
                length = bytes.LongLength;
                if (includeSha256) sha256 = Sha256Hex(bytes);
            }
            return new OfficeEmbeddedPayloadInfo(handle.Id, handle.Kind, handle.OwnerPartUri, handle.Edge.RelationshipId, part.Name,
                package.ContentTypeOf(part) ?? string.Empty, Path.GetFileName(part.Name.Replace('/', Path.DirectorySeparatorChar)),
                length, sha256);
        }

        private static string Sha256Hex(byte[] bytes) =>
            OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(bytes, 0, bytes.Length)).ToLowerInvariant();

        private OfficeEmbeddedPayloadSource CreatePayloadSource(PayloadHandle handle, Action<Action>? executeRead = null) {
            // An unopened part's length stays unknown rather than reading an unrequested payload.
            OfficeEmbeddedPayloadInfo info = CreatePayloadInfo(handle, includeSha256: false, readLength: false);
            ExcelPackage package = Package;
            return new OfficeEmbeddedPayloadSource(info, token => {
                token.ThrowIfCancellationRequested();
                return package.OpenRead(handle.Edge.Part);
            }, executeRead);
        }

        private OfficeEmbeddedPayloadInspection InspectMaterializedEmbeddedPayloads(OfficeEmbeddedPayloadInspectionOptions? options,
            CancellationToken cancellationToken, Action<Action> executeRead) =>
            new(FindEmbeddedPayloadHandles().Select(handle => CreatePayloadSource(handle, executeRead)).ToArray(), options, cancellationToken);

        private Stream OpenMaterializedEmbeddedPayload(string id, long maximumBytes, CancellationToken cancellationToken) {
            ArgumentOutOfRangeException.ThrowIfNegative(maximumBytes);
            cancellationToken.ThrowIfCancellationRequested();
            PayloadHandle handle = FindEmbeddedPayloadHandle(id);
            using var inspection = new OfficeEmbeddedPayloadInspection(new[] { CreatePayloadSource(handle) },
                new OfficeEmbeddedPayloadInspectionOptions {
                    MaxPayloads = 1, MaxPayloadBytes = maximumBytes, MaxTotalPayloadBytes = maximumBytes, MaxReadBytes = maximumBytes
                }, cancellationToken);
            return inspection.OpenRead(0, cancellationToken);
        }

        private IReadOnlyList<OfficeEmbeddedPayloadInfo> ReadMaterializedEmbeddedPayloads(bool includeSha256) =>
            FindEmbeddedPayloadHandles().Select(handle => CreatePayloadInfo(handle, includeSha256, readLength: true)).ToArray();

        private byte[] ReadPayloadBytes(ExcelPackagePart part, long? maxBytes) {
            using Stream stream = Package.OpenRead(part);
            return OfficeStreamReader.ReadAllBytes(stream, maxBytes);
        }

        private byte[] ExtractMaterializedEmbeddedPayload(string id, long? maxBytes) =>
            ReadPayloadBytes(FindEmbeddedPayloadHandle(id).Edge.Part, maxBytes);

        private void SaveMaterializedEmbeddedPayload(string id, string path, long? maxBytes) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            OfficeFileCommit.WriteAllBytes(path, ExtractMaterializedEmbeddedPayload(id, maxBytes));
        }

        private void ReplaceMaterializedEmbeddedPayload(string id, byte[] bytes) {
            PayloadHandle handle = FindEmbeddedPayloadHandle(id);
            if (bytes == null || bytes.Length == 0) throw new ArgumentException("Payload data cannot be empty.", nameof(bytes));
            Package.SetBytes(handle.Edge.Part, (byte[])bytes.Clone());
        }

        private bool RemoveMaterializedEmbeddedPayload(string id) {
            PayloadHandle? handle = FindEmbeddedPayloadHandles().FirstOrDefault(candidate => string.Equals(candidate.Id, id, StringComparison.Ordinal));
            if (handle == null) return false;
            ExcelPackage package = Package;
            if (handle.Edge.Owner is { } owner && package.Part(owner) is { } ownerPart) RemovePayloadReferences(package, ownerPart, handle.Edge.RelationshipId);
            package.DeleteRelatedPart(handle.Edge.Owner, handle.Edge.Part);
            return true;
        }

        /// <summary>Removes the OLE object and control markup that references a payload, and containers left empty.</summary>
        private static void RemovePayloadReferences(ExcelPackage package, ExcelPackagePart owner, string relationshipId) {
            if (package.Tree(owner) is not { } tree) return;
            var root = new OfficeXmlNode(tree, tree.Root);
            var references = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode element in PayloadDescendants(root)) {
                if (element.Attributes().Any(attribute => attribute.NamespaceUri == RelationshipsNamespaceUri && attribute.Value == relationshipId))
                    references.Add(element);
            }
            // Every reference is checked before any is removed, so a refused removal leaves the worksheet as it was.
            var targets = new List<OfficeXmlNode>(references.Count);
            foreach (OfficeXmlNode reference in references) {
                OfficeXmlNode target = KnownPayloadReferenceRoot(reference);
                if (target.IsNone) {
                    throw new InvalidOperationException(
                        $"The payload relationship '{relationshipId}' is referenced by unsupported element '{reference.LocalName}'. Replace or extract the payload instead of removing it.");
                }
                targets.Add(target);
            }
            foreach (OfficeXmlNode target in targets) {
                if (target.Parent.Exists) target.Remove();
            }
            foreach (OfficeXmlNode container in PayloadDescendants(root).Where(IsEmptyPayloadContainer).ToList()) {
                if (container.Parent.Exists) container.Remove();
            }
        }

        private static OfficeXmlNode KnownPayloadReferenceRoot(OfficeXmlNode element) {
            if (string.Equals(element.LocalName, "oleObject", StringComparison.OrdinalIgnoreCase)) {
                for (OfficeXmlNode ancestor = element.Parent; ancestor.Exists; ancestor = ancestor.Parent) {
                    if (string.Equals(ancestor.LocalName, "object", StringComparison.OrdinalIgnoreCase)) return ancestor;
                }
                return element;
            }
            return string.Equals(element.LocalName, "object", StringComparison.OrdinalIgnoreCase)
                || string.Equals(element.LocalName, "control", StringComparison.OrdinalIgnoreCase) ? element : default;
        }

        private static bool IsEmptyPayloadContainer(OfficeXmlNode element) =>
            (string.Equals(element.LocalName, "oleObjects", StringComparison.OrdinalIgnoreCase)
                || string.Equals(element.LocalName, "controls", StringComparison.OrdinalIgnoreCase))
            && element.Children().ToList().Count == 0;

        /// <summary>The elements below <paramref name="root"/>, in document order, without the root itself.</summary>
        private static List<OfficeXmlNode> PayloadDescendants(OfficeXmlNode root) {
            var result = new List<OfficeXmlNode>();
            for (OfficeXmlNode current = root.FirstChild; current.Exists; current = current.NextInSubtree(root)) {
                if (current.LocalName.Length != 0) result.Add(current);
            }
            return result;
        }

        // ---- VBA project ------------------------------------------------------------------------------------------

        private ExcelPartRef VbaProjectPart => WorkbookIfPresentForPayloads.FirstPartOfKind(ExcelPartKind.VbaProject);

        private ExcelPartRef WorkbookIfPresentForPayloads => OpenWorkbookPartOrNone;

        private bool HasVbaSignature(ExcelPartRef project) => VbaSignatures(project).Any();

        private IEnumerable<ExcelPackagePart> VbaSignatures(ExcelPartRef project) {
            ExcelPackage package = project.Package!;
            foreach (ExcelRelationship relationship in package.Relationships(project.Name)) {
                if (relationship.IsExternal || relationship.TargetPart == null || package.Part(relationship.TargetPart) is not { } target) continue;
                if (relationship.Type.IndexOf(VbaSignatureMarker, StringComparison.OrdinalIgnoreCase) >= 0
                    || (package.ContentTypeOf(target) ?? string.Empty).IndexOf(VbaSignatureMarker, StringComparison.OrdinalIgnoreCase) >= 0)
                    yield return target;
            }
        }

        private OfficeVbaProjectInfo? InspectMaterializedVbaProjectMetadata() {
            ExcelPartRef part = VbaProjectPart;
            return part.IsNone ? null : new OfficeVbaProjectInfo(part.Name, part.ContentType, -1, null, Array.Empty<string>(),
                HasVbaSignature(part), moduleInspectionRequested: false);
        }

        private OfficeVbaProjectInfo? InspectMaterializedVbaProject(bool includeSha256, long maxBytes) {
            ExcelPartRef part = VbaProjectPart;
            if (part.IsNone) return null;
            if (maxBytes <= 0) throw new ArgumentOutOfRangeException(nameof(maxBytes));
            byte[] bytes = ReadPayloadBytes(part.PackagePart!, maxBytes);
            return new OfficeVbaProjectInfo(part.Name, part.ContentType, bytes.LongLength, includeSha256 ? Sha256Hex(bytes) : null,
                OfficeVbaProjectInspector.GetModuleNames(bytes), HasVbaSignature(part));
        }

        private byte[]? ReadMaterializedMacroBytes(long? maxBytes) {
            ExcelPartRef part = VbaProjectPart;
            return part.IsNone ? null : ReadPayloadBytes(part.PackagePart!, maxBytes);
        }

        private void SaveMaterializedMacroBytes(string path, long? maxBytes) {
            if (ReadMaterializedMacroBytes(maxBytes) is not { } bytes) return;
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            OfficeFileCommit.WriteAllBytes(path, bytes);
        }

        private byte[]? ReadMaterializedVbaProject(long maximumBytes) => ReadMaterializedMacroBytes(maximumBytes);

        /// <summary>Checks signature authorization before the workbook's own metadata changes.</summary>
        private void EnsureCanReplaceMaterializedVbaProject(byte[] bytes, OfficeVbaWriteOptions options) {
            ValidateVbaRecoveryLimit(options);
            ExcelPartRef part = VbaProjectPart;
            if (part.Exists && !IsUnchangedVbaProject(part, bytes)) CheckVbaSignatureRemoval(part, options);
        }

        /// <summary>Writes the VBA project, adding the part when there is none and dropping signatures the change invalidates.</summary>
        private bool ReplaceMaterializedVbaProject(byte[] bytes, OfficeVbaWriteOptions options) {
            ValidateVbaRecoveryLimit(options);
            ExcelPartRef workbook = WorkbookPartRoot;
            ExcelPartRef existing = workbook.FirstPartOfKind(ExcelPartKind.VbaProject);
            if (existing.Exists && IsUnchangedVbaProject(existing, bytes)) return false;
            if (existing.Exists) CheckVbaSignatureRemoval(existing, options);
            ExcelPartRef part = existing.Exists ? existing : workbook.AddNewPart(ExcelPartKind.VbaProject);
            byte[]? original = existing.Exists ? existing.ReadAllBytes() : null;
            try {
                part.Feed((byte[])bytes.Clone());
                if (existing.Exists) {
                    foreach (ExcelPackagePart signature in VbaSignatures(part).ToList()) part.Package!.DeleteRelatedPart(part.Name, signature);
                }
                return true;
            } catch (Exception failure) {
                try {
                    if (original != null) part.Feed(original);
                    else workbook.DeletePart(part);
                } catch (Exception restorationFailure) {
                    throw new AggregateException("The VBA update failed and its original package data could not be restored. Discard this document instance.",
                        failure, restorationFailure);
                }
                throw;
            }
        }

        private static void ValidateVbaRecoveryLimit(OfficeVbaWriteOptions options) {
            if (options.MaximumRecoveryBytes < 1) throw new ArgumentOutOfRangeException(nameof(options.MaximumRecoveryBytes));
        }

        private void CheckVbaSignatureRemoval(ExcelPartRef part, OfficeVbaWriteOptions options) {
            if (HasVbaSignature(part) && !options.AllowSignatureRemoval) {
                throw new InvalidOperationException("Changing the VBA project invalidates its signatures. Explicit signature removal is required.");
            }
        }

        private static bool IsUnchangedVbaProject(ExcelPartRef part, byte[] bytes) {
            byte[] current = part.ReadAllBytes();
            return current.Length == bytes.Length && current.AsSpan().SequenceEqual(bytes);
        }

        // ---- Hidden package data ----------------------------------------------------------------------------------

        private const string CorePropertiesLocation = "/docProps/core.xml";
        private const string ExtendedPropertiesLocation = "/docProps/app.xml";
        private const string CustomPropertiesLocation = "/docProps/custom.xml";

        private void CollectHiddenPackageProperties(OfficeHiddenDataCollector collector) {
            const OfficeHiddenDataKind kind = OfficeHiddenDataKind.DocumentProperties;
            AddCore("creator", "Author");
            AddCore("lastModifiedBy", "Last modified by");
            if (ReadMaterializedCoreDate("lastPrinted") is DateTime printed) {
                collector.Add(kind, CorePropertiesLocation, "Last printed", printed.ToString("u", CultureInfo.InvariantCulture),
                    () => WriteMaterializedCoreDate("lastPrinted", null));
            }
            AddCore("revision", "Revision number");

            OfficeXmlNode extended = GetMaterializedPropertiesPart(ExcelPartKind.ApplicationProperties).Root;
            if (extended.Exists) {
                const int ep = OfficeXmlNamespaces.ExtendedProperties;
                AddExtended("Company", "Company");
                AddExtended("Manager", "Manager");
                AddExtended("Template", "Template");
                if (extended.Child(ep, "TotalTime") is var totalTime && (totalTime.IsNone || totalTime.InnerText != "0"))
                    AddExtended("TotalTime", "Total editing time (minutes)");
                AddExtended("HyperlinkBase", "Hyperlink base");

                void AddExtended(string name, string description) {
                    OfficeXmlNode element = extended.Child(ep, name);
                    if (element.IsNone || string.IsNullOrEmpty(element.InnerText)) return;
                    collector.Add(kind, ExtendedPropertiesLocation, description, element.InnerText, element.Remove);
                }
            }

            ExcelPartRef customPart = GetMaterializedPropertiesPart(ExcelPartKind.CustomProperties);
            OfficeXmlNode custom = customPart.Root;
            if (custom.Exists) {
                const int cp = OfficeXmlNamespaces.CustomProperties;
                foreach (OfficeXmlNode property in custom.Children(cp, "property").ToList()) {
                    string name = property.Attribute("name") ?? string.Empty;
                    collector.Add(OfficeHiddenDataKind.CustomProperties, CustomPropertiesLocation, "Custom property '" + name + "'",
                        property.InnerText, () => {
                            property.Remove();
                            RemoveCustomDocumentProperty(name);
                        });
                }
                if (collector.Removes(OfficeHiddenDataKind.CustomProperties) && custom.Children(cp, "property").ToList().Count == 0) {
                    DeleteMaterializedPropertiesPart(customPart);
                }
            }

            void AddCore(string name, string description) {
                string? value = ReadMaterializedCoreText(name);
                if (!string.IsNullOrEmpty(value)) collector.Add(kind, CorePropertiesLocation, description, value, () => WriteMaterializedCoreText(name, null));
            }
        }

        private void CollectHiddenPackagePayloads(OfficeHiddenDataCollector collector) {
            ExcelPackage package = Package;
            ExcelPartRef workbook = WorkbookPartRoot;
            foreach ((string _, ExcelPartRef part) in workbook.Parts.Where(pair => pair.Part.Kind == ExcelPartKind.CustomXml).ToList()) {
                string? rootNamespace = ReadCustomXmlRootNamespace(part);
                string? reason = rootNamespace == DataMashupNamespace
                    ? "Power Query stores the workbook's queries here; delete the queries in Excel to remove it."
                    : null;
                collector.Add(OfficeHiddenDataKind.CustomXml, part.Name, "Custom XML data part", rootNamespace,
                    reason == null ? () => workbook.DeletePart(part) : null, reason);
            }

            ExcelPartRef thumbnail = PackageRootPart(ExcelPartKind.Thumbnail);
            if (thumbnail.Exists) {
                collector.Add(OfficeHiddenDataKind.Thumbnail, thumbnail.Name, "Document thumbnail image", null,
                    () => package.DeleteRelatedPart(null, thumbnail.PackagePart!));
            }

            CollectHiddenImagesAndProvenance(package, collector);

            foreach (PackagePartEdge edge in EnumeratePackageParts(package)
                .Where(edge => (package.ContentTypeOf(edge.Part) ?? string.Empty).EndsWith(".printerSettings", StringComparison.OrdinalIgnoreCase))
                .ToList()) {
                collector.Add(OfficeHiddenDataKind.PrinterSettings, edge.Part.Name, "Printer settings", null, () => {
                    if (edge.Owner is { } owner && package.Part(owner) is { } ownerPart) RemovePrinterSettingsReferences(package, ownerPart, edge.RelationshipId);
                    package.DeleteRelatedPart(edge.Owner, edge.RelationshipId);
                });
            }
        }

        private static void CollectHiddenImagesAndProvenance(ExcelPackage package, OfficeHiddenDataCollector collector) {
            string manifest = "/" + OfficeHiddenDataAssets.PackageManifestPath;
            if (package.Part(manifest) is { } manifestPart) {
                byte[] payload = package.ReadBytes(manifestPart);
                if (OfficeHiddenDataAssets.ProcessPackageManifest(payload, manifest, collector)) package.DeletePart(manifestPart);
            }

            var related = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (ExcelPackagePart part in EnumeratePackageParts(package).Select(edge => edge.Part)
                .Distinct(OfficeReferenceEqualityComparer<ExcelPackagePart>.Instance).ToList()) {
                related.Add(part.Name);
                if (package.KindOf(part) != ExcelPartKind.Image) continue;
                byte[]? replacement = OfficeHiddenDataAssets.ProcessImage(package.ReadBytes(part), part.Name, collector);
                if (replacement != null) package.SetBytes(part, replacement);
            }

            foreach (string name in package.Opc.PartNames.ToList()) {
                if (related.Contains(name) || package.Opc.GetContentType(name)?.StartsWith("image/", StringComparison.OrdinalIgnoreCase) != true) continue;
                byte[]? replacement = OfficeHiddenDataAssets.ProcessImage(package.Opc.ReadPartBytes(name), name, collector, unused: true);
                if (replacement != null) package.Opc.ReplacePart(name, replacement, replacement.Length);
            }
        }

        /// <summary>Removes <c>printerSettings</c> elements, or other attributes, that reference a printer settings relationship.</summary>
        private static void RemovePrinterSettingsReferences(ExcelPackage package, ExcelPackagePart owner, string relationshipId) {
            if (package.Tree(owner) is not { } tree) return;
            foreach (OfficeXmlNode element in PayloadDescendants(new OfficeXmlNode(tree, tree.Root))) {
                foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                    if (attribute.NamespaceUri != RelationshipsNamespaceUri || attribute.Value != relationshipId) continue;
                    if (element.LocalName == "printerSettings") element.Remove();
                    else element.RemoveAttribute(OfficeXmlNamespaces.Relationships, attribute.LocalName);
                    break;
                }
            }
        }

        private static string? ReadCustomXmlRootNamespace(ExcelPartRef part) {
            try {
                using Stream stream = part.OpenRead();
                using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
                return reader.MoveToContent() == XmlNodeType.Element && reader.NamespaceURI.Length > 0 ? reader.NamespaceURI : null;
            } catch (XmlException) {
                return null;
            }
        }
    }
}
