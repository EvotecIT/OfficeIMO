using OfficeIMO.Core.Internal;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private HashSet<string> _loadedCustomPropertyNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        private const int CustomPropertiesNamespace = OfficeXmlNamespaces.CustomProperties;
        private const string CustomPropertiesContentType = "application/vnd.openxmlformats-officedocument.custom-properties+xml";

        private bool _customPropertiesDamaged;

        internal void LoadCustomDocumentProperties() {
            _customPropertiesDamaged = false;
            try {
                ReadCustomDocumentProperties();
            } catch (Exception exception) when (IsDamagedPart(exception)) {
                // The workbook opens without them. The part itself stays as it is, and saving changed properties still fails.
                RefreshCustomDocumentProperties(default);
                _customPropertiesDamaged = true;
            }
        }

        /// <summary>The kinds of document properties that are missing or damaged, for a read that reports them.</summary>
        internal IReadOnlyList<string> GetDamagedPropertyParts() {
            var damaged = new List<string>();
            Check("core", ExcelPartKind.CoreProperties, () => _ = Properties.Title);
            Check("application", ExcelPartKind.ApplicationProperties, () => _ = ApplicationProperties.ApplicationName);
            if (_customPropertiesDamaged || IsPackagePartMissing(ExcelPartKind.CustomProperties)) damaged.Add("custom");
            return damaged;

            void Check(string name, ExcelPartKind kind, Action read) {
                try {
                    read();
                    if (IsPackagePartMissing(kind)) damaged.Add(name);
                } catch (Exception exception) when (IsDamagedPart(exception)) {
                    damaged.Add(name);
                }
            }
        }

        /// <summary>True when the package refers to a part of this kind that it does not have.</summary>
        private bool IsPackagePartMissing(ExcelPartKind kind) {
            string type = ExcelPackagePartTypes.Get(kind).RelationshipType;
            return TryReadOwnedPackage((package, _) => IsMissing(package), out bool missing) ? missing : IsMissing(Package.Opc);

            bool IsMissing(OfficeOpcEditablePackage package) => package.GetRelatedPartName(null, type) is { } name && !package.PartExists(name);
        }

        internal static bool IsDamagedPart(Exception exception) => exception is InvalidDataException
            || exception is System.Xml.XmlException xml && !OfficeInvalidFile.IsXmlCharacterLimit(xml);

        private void ReadCustomDocumentProperties() {
            if (TryReadOwnedPackage((package, _) => {
                string? partName = package.GetRelatedPartName(null, CustomPropertiesRelationshipType);
                RefreshCustomDocumentProperties(partName == null ? default : ReadPartRoot(package, partName));
                return true;
            }, out _)) return;

            RefreshCustomDocumentProperties(GetMaterializedPropertiesPart(ExcelPartKind.CustomProperties).Root);
        }

        private void RefreshCustomDocumentProperties(OfficeXmlNode root) {
            var loadedProperties = new Dictionary<string, ExcelCustomPropertyEntry>(StringComparer.OrdinalIgnoreCase);
            _loadedCustomPropertyNames.Clear();
            _customDocumentPropertiesDirty = false;
            foreach (OfficeXmlNode property in root.Children(CustomPropertiesNamespace, "property")) {
                string? name = property.Attribute("name")?.Trim();
                if (string.IsNullOrWhiteSpace(name)) continue;
                try {
                    loadedProperties[name!] = new ExcelCustomPropertyEntry(property);
                    _loadedCustomPropertyNames.Add(name!);
                } catch (Exception exception) when (exception is FormatException or OverflowException or ArgumentException) {
                    // Malformed optional metadata stays opaque and must not prevent loading.
                }
            }

            CustomPropertyStore.ReplaceWith(loadedProperties);
        }

        internal bool HasCustomDocumentPropertiesDirty => _customDocumentPropertiesDirty;

        /// <summary>Keeps committed custom-property edits marked as unsaved until a native package write succeeds.</summary>
        internal void MarkCustomDocumentPropertiesPending() => _customDocumentPropertiesDirty = true;

        internal void SaveCustomDocumentProperties() {
            if (CustomProperties.Count == 0 && !_customDocumentPropertiesDirty) return;

            ExcelPartRef customPart = GetMaterializedPropertiesPart(ExcelPartKind.CustomProperties, create: CustomProperties.Count != 0);
            if (customPart.Exists) {
                if (WriteCustomProperties(customPart.Root)) customPart.SaveRoot();
                else DeleteMaterializedPropertiesPart(customPart);
            }
            CompleteCustomPropertiesSave();
        }

        private bool HasPendingOwnedCustomProperties => _customDocumentPropertiesDirty;

        private void WriteOwnedCustomProperties(OfficeOpcEditablePackage package) {
            if (!HasPendingOwnedCustomProperties) return;
            string? partName = package.GetRelatedPartName(null, CustomPropertiesRelationshipType);
            if (partName == null) {
                if (CustomProperties.Count == 0) return;
                partName = "/docProps/custom.xml";
                int index = 1;
                while (package.PartExists(partName)) partName = "/docProps/custom" + InvariantNumberText.Get(index++) + ".xml";
                OfficeXmlTree tree = package.CreateXmlPart(partName, CustomPropertiesContentType, CustomPropertiesNamespace, "Properties");
                tree.DeclareNamespace(tree.Root, string.Empty, OfficeXmlNamespaces.KnownUri(CustomPropertiesNamespace)!);
                tree.DeclareNamespace(tree.Root, "vt", OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.DocPropsVTypes)!);
                package.AddRelationship(null, CustomPropertiesRelationshipType, partName.Substring(1));
            }

            if (WriteCustomProperties(ReadPartRoot(package, partName))) return;
            OfficeXmlTree relationships = package.GetRelationships(null);
            for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship");
                node != OfficeXmlTree.NoNode;
                node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                string? id = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Id");
                if (id == null || package.GetRelationshipTarget(null, id) != partName) continue;
                relationships.Remove(node);
                break;
            }
            package.DeletePart(partName);
        }

        private bool WriteCustomProperties(OfficeXmlNode root) {
            var existing = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode property in root.Children(CustomPropertiesNamespace, "property")) {
                string? name = property.Attribute("name")?.Trim();
                if (!string.IsNullOrWhiteSpace(name)) existing[name!] = property;
            }
            var saved = CustomPropertyStore.Entries.OrderBy(pair => pair.Key, StringComparer.OrdinalIgnoreCase)
                .Select(pair => pair.Value.CreateXmlNode(pair.Key, root, existing.TryGetValue(pair.Key, out OfficeXmlNode element) ? element : default))
                .ToList();

            foreach (OfficeXmlNode property in root.Children(CustomPropertiesNamespace, "property").ToList()) {
                string? name = property.Attribute("name")?.Trim();
                if (!string.IsNullOrEmpty(name) && (_loadedCustomPropertyNames.Contains(name!) || CustomPropertyStore.ContainsKey(name!))) property.Remove();
            }

            var assignedIds = new HashSet<int>(root.Children(CustomPropertiesNamespace, "property").ToList()
                .Select(property => property.Int32Attribute("pid") ?? 0).Where(id => id >= 2));
            var retainedIds = new HashSet<int>(saved.Select(property => property.Int32Attribute("pid") ?? 0)
                .Where(id => id >= 2 && !assignedIds.Contains(id))
                .GroupBy(id => id).Where(group => group.Count() == 1).Select(group => group.Key));
            assignedIds.UnionWith(retainedIds);
            int nextId = 2;
            OfficeXmlNode last = root.LastChild;
            OfficeXmlNode insertBefore = last.LocalName == "extLst" ? last : default;
            foreach (OfficeXmlNode property in saved) {
                if (!retainedIds.Contains(property.Int32Attribute("pid") ?? 0)) {
                    while (!assignedIds.Add(nextId)) nextId++;
                    property.SetInt32Attribute("pid", nextId);
                }
                root.InsertBefore(property, insertBefore);
            }
            return root.FirstChild.Exists || root.HasAttributes;
        }

        private void CompleteCustomPropertiesSave() {
            _customDocumentPropertiesDirty = false;
            _loadedCustomPropertyNames = new HashSet<string>(CustomPropertyStore.Keys, StringComparer.OrdinalIgnoreCase);
        }

        private void DisqualifyDirectDataSetFastSaveState() {
            if (IsPackageDeferred && _directDataSetSaveCandidate == null && _materializedDirectDataSetFastSaveModel == null) return;
            MaterializeDeferredDataSetImport();
            ClearDirectDataSetSaveCandidate();
            _materializedDirectDataSetFastSaveModel = null;
            _materializedDirectDataSetFastSaveModelHasMaterializedWorksheet = false;
        }

        internal void MarkCustomDocumentPropertiesChanged() {
            _customDocumentPropertiesDirty = true;
            DisqualifyDirectDataSetFastSaveState();
            MarkPackageDirty();
        }
    }
}
