using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private HashSet<string> _loadedCustomPropertyNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Sets or replaces a custom workbook property.
        /// </summary>
        public void SetCustomDocumentProperty(string name, ExcelCustomProperty property) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);

            ArgumentNullException.ThrowIfNull(property);

            CustomProperties[name.Trim()] = property;
            _customDocumentPropertiesDirty = true;
            DisqualifyDirectDataSetFastSaveState();
            MarkPackageDirty();
        }

        /// <summary>
        /// Sets or replaces a custom workbook property, inferring the custom property type from the value.
        /// </summary>
        public void SetCustomDocumentProperty(string name, object? value) {
            SetCustomDocumentProperty(name, CreateCustomProperty(value));
        }

        /// <summary>
        /// Removes a custom workbook property.
        /// </summary>
        public bool RemoveCustomDocumentProperty(string name) {
            if (string.IsNullOrWhiteSpace(name)) {
                return false;
            }

            bool removed = CustomProperties.Remove(name.Trim());
            if (removed) {
                _customDocumentPropertiesDirty = true;
                DisqualifyDirectDataSetFastSaveState();
                MarkPackageDirty();
            }

            return removed;
        }

        private const int CustomPropertiesNamespace = OfficeXmlNamespaces.CustomProperties;
        private const string CustomPropertiesContentType = "application/vnd.openxmlformats-officedocument.custom-properties+xml";

        internal void LoadCustomDocumentProperties() {
            if (TryReadOwnedPackage((package, _) => {
                string? partName = package.GetRelatedPartName(null, CustomPropertiesRelationshipType);
                RefreshCustomDocumentProperties(partName == null ? default : ReadPartRoot(package, partName));
                return true;
            }, out _)) return;

            RefreshCustomDocumentProperties(OfficeXmlNode.FromSdk(_spreadSheetDocument.CustomFilePropertiesPart?.Properties));
        }

        private void RefreshCustomDocumentProperties(OfficeXmlNode root) {
            var loadedProperties = new Dictionary<string, ExcelCustomProperty>(StringComparer.OrdinalIgnoreCase);
            _loadedCustomPropertyNames.Clear();
            _customDocumentPropertiesDirty = false;
            foreach (OfficeXmlNode property in root.Children(CustomPropertiesNamespace, "property")) {
                string? name = property.Attribute("name")?.Trim();
                if (string.IsNullOrWhiteSpace(name)) continue;
                try {
                    var loaded = new ExcelCustomProperty(property);
                    if (CustomProperties.TryGetValue(name!, out ExcelCustomProperty existing)) {
                        existing.ReloadFrom(loaded);
                        loaded = existing;
                    }
                    loadedProperties[name!] = loaded;
                    _loadedCustomPropertyNames.Add(name!);
                } catch (Exception exception) when (exception is FormatException or OverflowException or ArgumentException) {
                    // Malformed optional metadata stays opaque and must not prevent loading.
                }
            }

            CustomProperties.ReplaceWith(loadedProperties);
        }

        internal bool HasCustomDocumentPropertiesDirty => _customDocumentPropertiesDirty;

        /// <summary>Keeps committed custom-property edits marked as unsaved until a native package write succeeds.</summary>
        internal void MarkCustomDocumentPropertiesPending() => _customDocumentPropertiesDirty = true;

        internal void SaveCustomDocumentProperties() {
            if (CustomProperties.Count == 0 && !_customDocumentPropertiesDirty) return;

            CustomFilePropertiesPart? customPart = _spreadSheetDocument.CustomFilePropertiesPart;
            if (customPart == null && CustomProperties.Count != 0) customPart = _spreadSheetDocument.AddCustomFilePropertiesPart();
            if (customPart != null) {
                Properties properties = customPart.Properties ??= new Properties();
                if (WriteCustomProperties(OfficeXmlNode.FromSdk(properties))) properties.Save();
                else _spreadSheetDocument.DeletePart(customPart);
            }
            CompleteCustomPropertiesSave();
        }

        private bool HasPendingOwnedCustomProperties =>
            _customDocumentPropertiesDirty || CustomProperties.Values.Any(property => property.HasInPlaceBinaryEdit);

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
            var saved = CustomProperties.OrderBy(pair => pair.Key, StringComparer.OrdinalIgnoreCase)
                .Select(pair => pair.Value.CreateXmlNode(pair.Key, root, existing.TryGetValue(pair.Key, out OfficeXmlNode element) ? element : default))
                .ToList();

            foreach (OfficeXmlNode property in root.Children(CustomPropertiesNamespace, "property").ToList()) {
                string? name = property.Attribute("name")?.Trim();
                if (!string.IsNullOrEmpty(name) && (_loadedCustomPropertyNames.Contains(name!) || CustomProperties.ContainsKey(name!))) property.Remove();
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
            _loadedCustomPropertyNames = new HashSet<string>(CustomProperties.Keys, StringComparer.OrdinalIgnoreCase);
        }

        private static ExcelCustomProperty CreateCustomProperty(object? value) {
            if (value == null) {
                return new ExcelCustomProperty(string.Empty);
            }

            if (value is ExcelCustomProperty customProperty) {
                return customProperty;
            }

            if (value is byte[] bytes) {
                return new ExcelCustomProperty(bytes);
            }

            if (value is bool boolean) {
                return new ExcelCustomProperty(boolean);
            }

            if (value is DateTime dateTime) {
                return new ExcelCustomProperty(dateTime);
            }

            if (value is DateTimeOffset dateTimeOffset) {
                return new ExcelCustomProperty(dateTimeOffset.UtcDateTime);
            }

            if (TryConvertToInt32(value, out int integer)) {
                return new ExcelCustomProperty(integer);
            }

            if (value is long or uint or ulong) {
                return new ExcelCustomProperty(value, ExcelCustomPropertyType.NumberInteger);
            }

            if (value is float or double or decimal) {
                return new ExcelCustomProperty(OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(value, System.Globalization.CultureInfo.InvariantCulture));
            }

            return new ExcelCustomProperty(System.Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty);
        }

        private static bool TryConvertToInt32(object value, out int result) {
            switch (value) {
                case byte byteValue:
                    result = byteValue;
                    return true;
                case sbyte sbyteValue:
                    result = sbyteValue;
                    return true;
                case short shortValue:
                    result = shortValue;
                    return true;
                case ushort ushortValue:
                    result = ushortValue;
                    return true;
                case int intValue:
                    result = intValue;
                    return true;
                case long longValue when longValue >= int.MinValue && longValue <= int.MaxValue:
                    result = (int)longValue;
                    return true;
                case uint uintValue when uintValue <= int.MaxValue:
                    result = (int)uintValue;
                    return true;
                case ulong ulongValue when ulongValue <= int.MaxValue:
                    result = (int)ulongValue;
                    return true;
                default:
                    result = default;
                    return false;
            }
        }

        private void DisqualifyDirectDataSetFastSaveState() {
            if (IsSdkDeferred && _directDataSetSaveCandidate == null && _materializedDirectDataSetFastSaveModel == null) return;
            MaterializeDeferredDataSetImport();
            ClearDirectDataSetSaveCandidate();
            _materializedDirectDataSetFastSaveModel = null;
            _materializedDirectDataSetFastSaveModelHasMaterializedWorksheet = false;
        }

        private void MarkCustomDocumentPropertiesChanged() {
            _customDocumentPropertiesDirty = true;
            DisqualifyDirectDataSetFastSaveState();
            MarkPackageDirty();
        }
    }
}
