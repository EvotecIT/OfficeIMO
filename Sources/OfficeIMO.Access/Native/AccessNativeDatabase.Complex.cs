namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeDatabase {
        internal AccessComplexDefinition? ResourceDefinition =>
            _tables.TryGetValue("MSysResources", out var resources)
                ? resources.Columns.FirstOrDefault(c => c.Name == "Data")?.ComplexDefinition : null;

        internal AccessNativeTable ResourceAttachments(AccessComplexDefinition? expected = null) {
            if (ResourceDefinition is not { Kind: AccessComplexKind.Attachment } stored ||
                expected != null && (stored.ForeignOrdinal != expected.ForeignOrdinal ||
                    stored.Table.DefinitionPage != expected.Table.DefinitionPage || stored.Table.Name != expected.Table.Name))
                throw new NotSupportedException("Expected the shared resource attachment definition.");
            var table = stored.Table;
            if (table.Model?.IsSystem != true || table.Name.Length != 39 ||
                !table.Name.StartsWith("f_", StringComparison.Ordinal) || !table.Name.EndsWith("_Data", StringComparison.Ordinal) ||
                !Guid.TryParseExact(table.Name.Substring(2, 32), "N", out _) ||
                _tables.Values.SelectMany(t => t.Columns).Count(c => c.ComplexDefinition?.Table == stored.Table) != 1)
                throw new NotSupportedException("Expected a dedicated MSysResources attachment table.");
            return stored.Table;
        }

        private void LoadComplexDefinitions(CancellationToken cancellation) {
            if (!_tables.TryGetValue("MSysComplexColumns", out AccessNativeTable? metadata)) return;
            RequireFields(metadata, "ComplexID", "ConceptualTableID", "FlatTableID", "ComplexTypeObjectID", "ColumnName");
            Dictionary<int, (int Table, int Flat, int Type, string? Column)> definitions = new Dictionary<int, (int Table, int Flat, int Type, string? Column)>();
            using (AccessNativeRowCursor rows = new AccessNativeRowCursor(metadata, cancellation, rowLimit: MaxCatalogObjects)) while (rows.Read(cancellation)) {
                int id = Convert.ToInt32(RequiredField(metadata, rows, "ComplexID", cancellation));
                if (definitions.ContainsKey(id)) throw new InvalidDataException("Native Access complex definitions are ambiguous or exceed their limit.");
                if (definitions.Count == MaxCatalogObjects) throw new OfficeLimitExceededException(OfficeLimitOwners.Access, nameof(AccessLoadOptions.MaxCatalogObjects), MaxCatalogObjects, message: "Native Access complex definitions are ambiguous or exceed their limit.");
                definitions.Add(id, (Convert.ToInt32(RequiredField(metadata, rows, "ConceptualTableID", cancellation)), Convert.ToInt32(RequiredField(metadata, rows, "FlatTableID", cancellation)),
                    Convert.ToInt32(RequiredField(metadata, rows, "ComplexTypeObjectID", cancellation)), RequiredName(metadata, rows, "ColumnName", cancellation)));
            }
            foreach (AccessNativeTable? table in _tables.Values.ToArray()) foreach (AccessNativeColumn? column in table.Columns.Where(x => x.Type == 18)) {
                cancellation.ThrowIfCancellationRequested();
                if (!definitions.TryGetValue(column.ComplexId, out (int Table, int Flat, int Type, string? Column) definition) || definition.Table != table.DefinitionPage || !StringComparer.OrdinalIgnoreCase.Equals(column.Name, definition.Column)) throw new InvalidDataException("Native Access structured field does not match its complex catalog definition.");
                if (!_definitions.TryGetValue(definition.Flat, out AccessNativeTable? flat) || !_definitions.TryGetValue(definition.Type, out AccessNativeTable? type) || flat.Model == null) throw new InvalidDataException("Native Access complex backing schema is missing.");
                    AccessNativeColumn[] values = flat.Columns.Where(x => type.Columns.Any(t => StringComparer.OrdinalIgnoreCase.Equals(t.Name, x.Name))).ToArray();
                    AccessNativeColumn[] keys = flat.Columns.Where(x => !values.Contains(x)).ToArray();
                    AccessNativeColumn[] foreign = keys.Where(x => (x.ExtraFlags & 8) != 0).ToArray();
                if (foreign.Length == 0) foreign = keys.Where(x => x.Type == 4 && (x.Flags & 4) == 0).ToArray();
                if (foreign.Length != 1 || !keys.Any(x => (x.Flags & 4) != 0)) throw new InvalidDataException("Native Access complex key fields are missing or ambiguous.");
                AccessComplexKind kind = type.Name.Equals("MSysComplexType_Attachment", StringComparison.OrdinalIgnoreCase) ? AccessComplexKind.Attachment
                    : type.Name.StartsWith("MSysComplexTypeVH_", StringComparison.OrdinalIgnoreCase) ? AccessComplexKind.VersionHistory
                    : values.Length == 1 ? AccessComplexKind.MultiValue : AccessComplexKind.Unknown;
                column.ComplexDefinition = new AccessComplexDefinition(flat, flat.Columns.IndexOf(foreign[0]), kind, values.Select(x => x.Model!).ToArray());
                column.Model!.ComplexDefinition = column.ComplexDefinition;
                if (kind == AccessComplexKind.Unknown) column.Model.Diagnostics = Array.AsReadOnly(new[] { AccessDiagnostics.Create("access.complex.opaque-structure", "The complex backing rows and exact field payloads remain available without coercion.", column.Model.Id) });
            }
        }
    }
}
