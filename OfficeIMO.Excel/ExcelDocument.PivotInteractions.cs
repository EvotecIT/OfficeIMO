using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const int MaximumPivotInteractionPartCharacters = 1_000_000;
        /// <summary>
        /// Adds slicer cache metadata bound to a validated pivot table field.
        /// </summary>
        /// <remarks>
        /// This authors and validates cache metadata. Excel-compatible software is still required to materialize the slicer UI shape.
        /// </remarks>
        public ExcelPackagePartInfo AddPivotSlicerCache(string pivotTableName, string sourceField, string? cacheName = null) {
            ExcelPivotTableInfo pivot = ValidatePivotInteractionBinding(pivotTableName, sourceField);
            IReadOnlyList<ExcelPivotInteractionCacheInfo> existingCaches = GetWorkbookSlicerCaches();
            string name = string.IsNullOrWhiteSpace(cacheName)
                ? CreateUniquePivotInteractionCacheName("Slicer", sourceField, existingCaches)
                : EnsureUniquePivotInteractionCacheName(cacheName!, existingCaches);
            return AddWorkbookSlicerCache(new ExcelSlicerCacheOptions {
                Name = name,
                SourceName = sourceField.Trim(),
                PivotTableName = pivot.Name
            });
        }

        /// <summary>
        /// Adds timeline cache metadata bound to a validated pivot table field.
        /// </summary>
        /// <remarks>
        /// This authors and validates cache metadata. Excel-compatible software is still required to materialize the timeline UI shape.
        /// </remarks>
        public ExcelPackagePartInfo AddPivotTimelineCache(string pivotTableName, string sourceField, string? cacheName = null) {
            ExcelPivotTableInfo pivot = ValidatePivotInteractionBinding(pivotTableName, sourceField);
            if (!IsDateOnlyPivotSourceField(pivot, sourceField.Trim())) {
                throw new ArgumentException(
                    $"Field '{sourceField}' is not a date-only source field and cannot be used for a timeline binding.",
                    nameof(sourceField));
            }
            IReadOnlyList<ExcelPivotInteractionCacheInfo> existingCaches = GetWorkbookTimelineCaches();
            string name = string.IsNullOrWhiteSpace(cacheName)
                ? CreateUniquePivotInteractionCacheName("Timeline", sourceField, existingCaches)
                : EnsureUniquePivotInteractionCacheName(cacheName!, existingCaches);
            return AddWorkbookTimelineCache(new ExcelTimelineCacheOptions {
                Name = name,
                SourceName = sourceField.Trim(),
                PivotTableName = pivot.Name
            });
        }

        /// <summary>Returns workbook-level slicer cache metadata parts.</summary>
        public IReadOnlyList<ExcelPivotInteractionCacheInfo> GetWorkbookSlicerCaches() {
            return GetWorkbookPivotInteractionCaches(ExcelPivotInteractionCacheKind.Slicer);
        }

        /// <summary>Returns workbook-level timeline cache metadata parts.</summary>
        public IReadOnlyList<ExcelPivotInteractionCacheInfo> GetWorkbookTimelineCaches() {
            return GetWorkbookPivotInteractionCaches(ExcelPivotInteractionCacheKind.Timeline);
        }

        private ExcelPivotTableInfo ValidatePivotInteractionBinding(string pivotTableName, string sourceField) {
            if (string.IsNullOrWhiteSpace(pivotTableName)) {
                throw new ArgumentNullException(nameof(pivotTableName));
            }
            if (string.IsNullOrWhiteSpace(sourceField)) {
                throw new ArgumentNullException(nameof(sourceField));
            }

            List<ExcelPivotTableInfo> matches = GetPivotTables()
                .Where(pivot => string.Equals(pivot.Name, pivotTableName.Trim(), StringComparison.OrdinalIgnoreCase))
                .ToList();
            if (matches.Count == 0) {
                throw new ArgumentException($"Pivot table '{pivotTableName}' was not found.", nameof(pivotTableName));
            }
            if (matches.Count > 1) {
                throw new InvalidOperationException($"Pivot table name '{pivotTableName}' is ambiguous in this workbook.");
            }

            ExcelPivotTableInfo pivot = matches[0];
            string field = sourceField.Trim();
            bool found = pivot.Fields.Any(item => string.Equals(item.FieldName, field, StringComparison.OrdinalIgnoreCase))
                || pivot.RowFields.Any(item => string.Equals(item, field, StringComparison.OrdinalIgnoreCase))
                || pivot.ColumnFields.Any(item => string.Equals(item, field, StringComparison.OrdinalIgnoreCase))
                || pivot.PageFields.Any(item => string.Equals(item, field, StringComparison.OrdinalIgnoreCase))
                || pivot.DataFields.Any(item => string.Equals(item.FieldName, field, StringComparison.OrdinalIgnoreCase));
            if (!found) {
                throw new ArgumentException($"Field '{sourceField}' was not found in pivot table '{pivot.Name}'.", nameof(sourceField));
            }

            return pivot;
        }

        private bool IsDateOnlyPivotSourceField(ExcelPivotTableInfo pivot, string sourceField) {
            PivotTablePart? pivotPart = FindPivotTablePart(pivot);
            PivotXml.CacheField? cacheField = pivotPart?
                .PivotTableCacheDefinitionPart?
                .ReadPivotCacheDefinitionXml()?
                .CacheFields?
                .Elements<PivotXml.CacheField>()
                .FirstOrDefault(field => string.Equals(field.Name, sourceField, StringComparison.OrdinalIgnoreCase));
            PivotXml.SharedItems? sharedItems = cacheField?.SharedItems;
            if (sharedItems != null) {
                bool containsDate = sharedItems.ContainsDate == true
                    || sharedItems.Elements<PivotXml.DateTimeItem>().Any();
                bool containsNonDate = sharedItems.ContainsString == true
                    || sharedItems.ContainsNumber == true
                    || sharedItems.ChildElements.Any(item => !(item is PivotXml.DateTimeItem) && !(item is PivotXml.MissingItem));
                if (containsDate || containsNonDate) {
                    return containsDate && !containsNonDate;
                }
            }

            return TryIsDateOnlyPivotSourceFieldFromCurrentSource(
                pivot, sourceField, pivotPart) == true;
        }

        private PivotTablePart? FindPivotTablePart(ExcelPivotTableInfo pivot) {
            return WorkbookPartRoot.WorksheetParts
                .SelectMany(part => part.PivotTableParts)
                .FirstOrDefault(part =>
                    part.ReadPivotTableDefinitionXml()?.CacheId == pivot.CacheId
                    && string.Equals(part.ReadPivotTableDefinitionXml()?.Name, pivot.Name, StringComparison.OrdinalIgnoreCase));
        }

        private bool? TryIsDateOnlyPivotSourceFieldFromCurrentSource(
            ExcelPivotTableInfo pivot,
            string sourceField,
            PivotTablePart? pivotPart) {
            if (string.IsNullOrWhiteSpace(pivot.SourceSheet)
                || string.IsNullOrWhiteSpace(pivot.SourceRange)
                || !ExcelA1.TryParseRange(pivot.SourceRange!.Replace("$", string.Empty), out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                return null;
            }

            ExcelSheet? sourceSheet = GetPivotInteractionSheetsForCurrentLock().FirstOrDefault(sheet =>
                string.Equals(sheet.Name, pivot.SourceSheet, StringComparison.OrdinalIgnoreCase));
            if (sourceSheet == null) {
                return null;
            }

            List<string> normalizedHeaders = sourceSheet.BuildPivotHeaders(firstRow, firstColumn, lastColumn);
            List<PivotXml.CacheField> databaseFields = pivotPart?
                .PivotTableCacheDefinitionPart?
                .ReadPivotCacheDefinitionXml()?
                .CacheFields?
                .Elements<PivotXml.CacheField>()
                .Where(field => field.DatabaseField != false)
                .ToList() ?? new List<PivotXml.CacheField>();
            int sourceFieldIndex = databaseFields.FindIndex(field =>
                string.Equals(field.Name, sourceField, StringComparison.OrdinalIgnoreCase));
            if (sourceFieldIndex < 0) {
                sourceFieldIndex = normalizedHeaders.FindIndex(header =>
                    string.Equals(header, sourceField, StringComparison.OrdinalIgnoreCase));
            }
            if (sourceFieldIndex < 0 || sourceFieldIndex >= normalizedHeaders.Count) {
                return false;
            }

            int sourceColumn = firstColumn + sourceFieldIndex;

            bool foundDate = false;
            for (int row = firstRow + 1; row <= lastRow; row++) {
                if (!sourceSheet.TryGetCellValueSnapshot(row, sourceColumn, out ExcelNativeCellValueInfo? value)) {
                    continue;
                }
                if (value!.Kind == ExcelCellValueKind.Text && value.Text.Length == 0) {
                    continue;
                }
                if (value!.Kind != ExcelCellValueKind.DateTime
                    && !sourceSheet.IsPivotDateSourceValue(row, sourceColumn)) {
                    return false;
                }

                foundDate = true;
            }

            return foundDate;
        }

        private IReadOnlyList<ExcelSheet> GetPivotInteractionSheetsForCurrentLock() {
            var workbookLock = EnsureLock();
            return Locking.IsNoLock || workbookLock.IsWriteLockHeld || workbookLock.IsReadLockHeld
                ? GetSheetsForLockedOperation()
                : Sheets;
        }

        private IReadOnlyList<ExcelPivotInteractionCacheInfo> GetWorkbookPivotInteractionCaches(ExcelPivotInteractionCacheKind kind) {
            var caches = new List<ExcelPivotInteractionCacheInfo>();
            foreach (IdPartPair pair in WorkbookPartRoot.Parts) {
                OpenXmlPart part = pair.OpenXmlPart;
                if (IsCombinedPivotInteractionMetadataPart(part)) {
                    AddCombinedPivotInteractionCaches(caches, part, pair.RelationshipId, kind);
                    continue;
                }
                if (!IsCurrentPivotInteractionMetadataPart(part, kind)
                    && !IsLegacyOfficeImoPivotInteractionMetadataPart(part, kind)) {
                    continue;
                }

                try {
                    XDocument xml = XDocument.Parse(ReadPivotInteractionPartText(part));
                    XElement? root = xml.Root;
                    if (root == null) {
                        continue;
                    }

                    string name = (string?)root.Attribute("name") ?? string.Empty;
                    string? sourceName = (string?)root.Attribute("sourceName");
                    string? pivotTableName = root.Attributes()
                            .FirstOrDefault(attribute => attribute.Name.LocalName == "pivotTableName")?.Value
                        ?? root.Descendants().FirstOrDefault(element => element.Name.LocalName == "pivotTable")?.Attribute("name")?.Value;
                    caches.Add(new ExcelPivotInteractionCacheInfo(kind, name, sourceName, pivotTableName, pair.RelationshipId));
                } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException) {
                    caches.Add(new ExcelPivotInteractionCacheInfo(kind, string.Empty, null, null, pair.RelationshipId));
                }
            }

            return caches
                .OrderBy(cache => cache.Name, StringComparer.OrdinalIgnoreCase)
                .ThenBy(cache => cache.RelationshipId, StringComparer.Ordinal)
                .ToList();
        }

        private static void AddCombinedPivotInteractionCaches(
            List<ExcelPivotInteractionCacheInfo> caches,
            OpenXmlPart part,
            string relationshipId,
            ExcelPivotInteractionCacheKind kind) {
            try {
                XDocument xml = XDocument.Parse(ReadPivotInteractionPartText(part));
                string expectedName = kind == ExcelPivotInteractionCacheKind.Slicer
                    ? "pivotSlicerBinding"
                    : "pivotTimelineBinding";
                foreach (XElement binding in xml.Descendants().Where(element =>
                    string.Equals(element.Name.LocalName, expectedName, StringComparison.Ordinal))) {
                    XElement metadata = string.Equals((string?)binding.Attribute("customPayload"), "true", StringComparison.OrdinalIgnoreCase)
                        ? binding.Elements().FirstOrDefault() ?? binding
                        : binding;
                    caches.Add(new ExcelPivotInteractionCacheInfo(
                        kind,
                        (string?)metadata.Attribute("name") ?? string.Empty,
                        (string?)metadata.Attribute("sourceName"),
                        (string?)metadata.Attribute("pivotTableName"),
                        relationshipId));
                }
            } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException) {
                caches.Add(new ExcelPivotInteractionCacheInfo(kind, string.Empty, null, null, relationshipId));
            }
        }

        private static bool IsCombinedPivotInteractionMetadataPart(OpenXmlPart part) {
            if (string.Equals(part.ContentType, WorkbookPivotInteractionContentType, StringComparison.OrdinalIgnoreCase)
                && string.Equals(part.RelationshipType, WorkbookPivotInteractionRelationshipType, StringComparison.Ordinal)) {
                return true;
            }

            if (part is not CustomXmlPart) {
                return false;
            }

            try {
                XDocument xml = XDocument.Parse(ReadPivotInteractionPartText(part));
                return xml.Root != null
                    && string.Equals(xml.Root.Name.LocalName, "pivotInteractionBindings", StringComparison.Ordinal)
                    && string.Equals(xml.Root.Name.NamespaceName, WorkbookPivotInteractionNamespace, StringComparison.Ordinal);
            } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException) {
                return false;
            }
        }

        private static bool CombinedPivotInteractionMetadataContains(
            OpenXmlPart part,
            ExcelPivotInteractionCacheKind kind) {
            if (!IsCombinedPivotInteractionMetadataPart(part)) {
                return false;
            }

            try {
                XDocument xml = XDocument.Parse(ReadPivotInteractionPartText(part));
                string expectedName = kind == ExcelPivotInteractionCacheKind.Slicer
                    ? "pivotSlicerBinding"
                    : "pivotTimelineBinding";
                return xml.Descendants().Any(element =>
                    string.Equals(element.Name.LocalName, expectedName, StringComparison.Ordinal));
            } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException) {
                return false;
            }
        }

        private static bool IsCurrentPivotInteractionMetadataPart(OpenXmlPart part, ExcelPivotInteractionCacheKind kind) {
            string contentType = kind == ExcelPivotInteractionCacheKind.Slicer
                ? WorkbookSlicerCacheContentType
                : WorkbookTimelineCacheContentType;
            string relationshipType = kind == ExcelPivotInteractionCacheKind.Slicer
                ? WorkbookSlicerCacheRelationshipType
                : WorkbookTimelineCacheRelationshipType;
            return string.Equals(part.ContentType, contentType, StringComparison.OrdinalIgnoreCase)
                && string.Equals(part.RelationshipType, relationshipType, StringComparison.Ordinal);
        }

        private static bool IsLegacyOfficeImoPivotInteractionMetadataPart(OpenXmlPart part, ExcelPivotInteractionCacheKind kind) {
            string contentType = kind == ExcelPivotInteractionCacheKind.Slicer
                ? MicrosoftWorkbookSlicerCacheContentType
                : MicrosoftWorkbookTimelineCacheContentType;
            string relationshipType = kind == ExcelPivotInteractionCacheKind.Slicer
                ? MicrosoftWorkbookSlicerCacheRelationshipType
                : MicrosoftWorkbookTimelineCacheRelationshipType;
            if (!string.Equals(part.ContentType, contentType, StringComparison.OrdinalIgnoreCase)
                || !string.Equals(part.RelationshipType, relationshipType, StringComparison.Ordinal)) {
                return false;
            }

            try {
                XDocument xml = XDocument.Parse(ReadPivotInteractionPartText(part));
                XElement? root = xml.Root;
                string expectedRootName = kind == ExcelPivotInteractionCacheKind.Slicer
                    ? "slicerCacheDefinition"
                    : "timelineCacheDefinition";
                string expectedNamespace = kind == ExcelPivotInteractionCacheKind.Slicer
                    ? MicrosoftWorkbookSlicerCacheNamespace
                    : MicrosoftWorkbookTimelineCacheNamespace;

                // The legacy writer used native root names with flat name/sourceName metadata and no native payload children.
                // PivotTableName was optional, so preserve both legacy shapes without classifying populated native caches as metadata.
                string? pivotTableName = (string?)root?.Attribute("pivotTableName");
                string? sourceName = (string?)root?.Attribute("sourceName");
                return root != null
                    && string.Equals(root.Name.NamespaceName, expectedNamespace, StringComparison.Ordinal)
                    && string.Equals(root.Name.LocalName, expectedRootName, StringComparison.Ordinal)
                    && (!string.IsNullOrWhiteSpace(pivotTableName)
                        || !string.IsNullOrWhiteSpace(sourceName) && !root.Elements().Any());
            } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException) {
                return false;
            }
        }

        private static string ReadPivotInteractionPartText(OpenXmlPart part) {
            using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
            using var reader = new StreamReader(stream, Encoding.UTF8);
            var text = new StringBuilder();
            var buffer = new char[4096];
            while (true) {
                int read = reader.ReadBlock(buffer, 0, buffer.Length);
                if (read == 0) return text.ToString();
                if (text.Length > MaximumPivotInteractionPartCharacters - read) {
                    throw new InvalidDataException(
                        "Pivot interaction metadata exceeds the supported character limit.");
                }
                text.Append(buffer, 0, read);
            }
        }

        private static string EnsureUniquePivotInteractionCacheName(
            string candidate,
            IReadOnlyList<ExcelPivotInteractionCacheInfo> existingCaches) {
            string normalized = candidate.Trim();
            if (normalized.Length == 0) {
                throw new ArgumentNullException(nameof(candidate));
            }
            if (normalized.Length > 255) {
                throw new ArgumentException("Pivot interaction cache names cannot exceed 255 characters.", nameof(candidate));
            }
            if (existingCaches.Any(cache => string.Equals(cache.Name, normalized, StringComparison.OrdinalIgnoreCase))) {
                throw new InvalidOperationException($"Pivot interaction cache '{normalized}' already exists.");
            }

            return normalized;
        }

        private static string CreatePivotInteractionCacheName(string prefix, string sourceField) {
            var builder = new StringBuilder(prefix.Length + sourceField.Length + 1);
            builder.Append(prefix);
            builder.Append('_');
            foreach (char character in sourceField.Trim()) {
                builder.Append(char.IsLetterOrDigit(character) || character == '_' ? character : '_');
            }

            return builder.Length > 255 ? builder.ToString(0, 255) : builder.ToString();
        }

        private static string CreateUniquePivotInteractionCacheName(
            string prefix,
            string sourceField,
            IReadOnlyList<ExcelPivotInteractionCacheInfo> existingCaches) {
            string baseName = CreatePivotInteractionCacheName(prefix, sourceField);
            var existingNames = new HashSet<string>(
                existingCaches.Select(cache => cache.Name),
                StringComparer.OrdinalIgnoreCase);
            if (!existingNames.Contains(baseName)) {
                return baseName;
            }

            long maximumSuffix = (long)existingNames.Count + 1L;
            for (long suffix = 2; suffix <= maximumSuffix; suffix++) {
                string suffixText = "_" + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture);
                int baseLength = Math.Min(baseName.Length, 255 - suffixText.Length);
                string candidate = baseName.Substring(0, baseLength) + suffixText;
                if (!existingNames.Contains(candidate)) {
                    return candidate;
                }
            }

            throw new InvalidOperationException("Unable to generate a unique pivot interaction cache name.");
        }
    }
}
