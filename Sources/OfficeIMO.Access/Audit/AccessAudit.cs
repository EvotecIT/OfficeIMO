using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        /// <summary>
        /// Lists the decoded objects and the dependencies between them without running anything. Raw code, SQL,
        /// connection strings, paths and table rows are left out; fingerprints stand in for them.
        /// </summary>
        public AccessAuditSnapshot Audit(CancellationToken cancellationToken = default) => AccessAudit.Inspect(this, cancellationToken);

        /// <summary>
        /// Compares this database with a later version of it: objects, their properties and references, and the rows of
        /// one selected table. Row comparison needs a single-column primary key and scalar or binary fields.
        /// </summary>
        public AccessAuditComparison CompareTo(AccessDocument other, AccessCompareOptions? options = null,
            CancellationToken cancellationToken = default) {
            options ??= new AccessCompareOptions();
            options.Validate();
            return AccessAudit.Compare(this, other, options.TableName, options.MaxRows, cancellationToken);
        }
    }

    internal static partial class AccessAudit {
        private const int ReportSchemaVersion = 1;

        internal static AccessAuditSnapshot Inspect(AccessDocument document, CancellationToken cancellationToken) {
            document.EnsureNotDisposed();
            if (document.HasActiveUpdate) throw new InvalidOperationException("Finish the Access update before running an audit.");
            cancellationToken.ThrowIfCancellationRequested();

            var objects = new List<AccessAuditObject>();
            var references = new List<AccessAuditReference>();
            var identities = new Dictionary<Guid, AuditIdentity>();
            var diagnostics = new SortedSet<string>(StringComparer.Ordinal);
            AddDiagnostics(diagnostics, document.Diagnostics);

            foreach (AccessTable table in document.Tables) {
                cancellationToken.ThrowIfCancellationRequested();
                identities.Add(table.Id, new AuditIdentity("table", table.Name));
                foreach (AccessColumn column in table.Columns) {
                    identities.Add(column.Id, new AuditIdentity("column", column.Name, table.Name));
                    AddDiagnostics(diagnostics, column.Diagnostics);
                }

                AddDiagnostics(diagnostics, table.Diagnostics);
                objects.Add(DescribeTable(table));
                if (table.IsLinked) references.Add(new AccessAuditReference("table", table.Name, "linked-source", "external", null, null, null));
            }

            foreach (AccessQueryDefinition query in document.Queries) {
                cancellationToken.ThrowIfCancellationRequested();
                identities.Add(query.Id, new AuditIdentity("query", query.Name));
                AddDiagnostics(diagnostics, query.Diagnostics);
                objects.Add(DescribeQuery(query));
            }

            foreach (AccessRelationship relationship in document.Relationships) {
                cancellationToken.ThrowIfCancellationRequested();
                identities.Add(relationship.Id, new AuditIdentity("relationship", relationship.Name));
                objects.Add(DescribeRelationship(relationship));
            }

            var handlers = document.ReadAuditHandlers(cancellationToken);
            AddApplicationObjects(document.Forms, "form", objects, references, identities, diagnostics, handlers, cancellationToken);
            AddApplicationObjects(document.Reports, "report", objects, references, identities, diagnostics, handlers, cancellationToken);
            AddApplicationObjects(document.Macros, "macro", objects, references, identities, diagnostics, handlers, cancellationToken);

            AddVbaProject(document.VbaProject, objects, references, cancellationToken);

            foreach (AccessVbaModuleInfo module in document.VbaProject.Modules) {
                cancellationToken.ThrowIfCancellationRequested();
                var properties = new List<AccessAuditProperty>();
                Add(properties, "procedural", module.IsProcedural);
                Add(properties, "private", module.IsPrivate);
                Add(properties, "readOnly", module.IsReadOnly);
                Add(properties, "sourceSha256", DigestText(module.Source));
                objects.Add(new AccessAuditObject("vba-module", module.Name, module.Source == null ? "opaque" : "decoded", properties.ToArray()));
                references.Add(new AccessAuditReference("vba-module", module.Name, "vba-references", "unresolved", null, null, null));
            }

            AddDataMacros(document, objects, references, cancellationToken);
            AddResources(document.Resources, objects, cancellationToken);

            AddDiagnostics(diagnostics, document.VbaProject.Diagnostics);
            foreach (AccessDependency dependency in document.Dependencies) {
                cancellationToken.ThrowIfCancellationRequested();
                // AddDesigner already records each event at its exact node and property.
                if (dependency.Kind == "event-macro") continue;
                if (!identities.TryGetValue(dependency.SourceObjectId, out AuditIdentity? source)) continue;
                AuditIdentity? target = dependency.TargetObjectId is Guid targetId && identities.TryGetValue(targetId, out AuditIdentity? resolved) ? resolved : null;
                references.Add(new AccessAuditReference(source.Kind, source.Name, dependency.Kind,
                    target == null ? "unresolved" : "resolved", target?.Kind, target?.Name, target?.Table,
                    unresolvedSha256: target == null ? DigestText(dependency.Reference) : null));
            }

            return new AccessAuditSnapshot(ReportSchemaVersion, document.Format, document.Profile,
                document.CatalogStatus, document.Forms.CatalogStatus, document.Reports.CatalogStatus,
                document.Macros.CatalogStatus, document.VbaProject.CatalogStatus,
                document.Inspection?.Sha256, document.Inspection?.Length, document.NativeDatabase?.SelectedTables != null,
                objects.OrderBy(item => item.Kind, StringComparer.Ordinal).ThenBy(item => item.Name, StringComparer.Ordinal).ToArray(),
                SortReferences(references), diagnostics.ToArray());
        }

        private static AccessAuditObject DescribeTable(AccessTable table) {
            var properties = new List<AccessAuditProperty>();
            if (table.LinkedTable is AccessLinkedTableInfo link) {
                Add(properties, "sourceSha256", DigestText(link.Source));
                Add(properties, "externalTableSha256", DigestText(link.ForeignTableName));
                Add(properties, "connectionSha256", DigestText(link.Connection));
            } else {
                Add(properties, "rowCount", table.RowCount);
            }
            Add(properties, "opaquePropertiesSha256", DigestOpaque(table.NativeProperties));
            for (int ordinal = 0; ordinal < table.Columns.Count; ordinal++) {
                AccessColumn column = table.Columns.Items[ordinal];
                string prefix = Indexed("columns", ordinal);
                Add(properties, prefix + ".name", column.Name);
                Add(properties, prefix + ".type", column.DataType);
                Add(properties, prefix + ".maxLength", column.MaxLength);
                Add(properties, prefix + ".precision", column.Precision);
                Add(properties, prefix + ".scale", column.Scale);
                Add(properties, prefix + ".autoNumber", column.IsAutoNumber);
                Add(properties, prefix + ".calculated", column.IsCalculated);
                Add(properties, prefix + ".richText", column.IsRichText);
                Add(properties, prefix + ".hyperlink", column.IsHyperlink);
                Add(properties, prefix + ".complexKind", column.ComplexDefinition?.Kind);
            }

            foreach (var (index, ordinal) in table.Indexes.OrderBy(item => item.Name, StringComparer.Ordinal).Select((item, indexOrdinal) => (item, indexOrdinal))) {
                string prefix = Indexed("indexes", ordinal);
                Add(properties, prefix + ".name", index.Name);
                Add(properties, prefix + ".primary", index.IsPrimaryKey);
                Add(properties, prefix + ".unique", index.IsUnique);
                Add(properties, prefix + ".foreignKey", index.IsForeignKey);
                for (int field = 0; field < index.Columns.Count; field++) {
                    string key = prefix + "." + Indexed("columns", field);
                    Add(properties, key + ".name", index.Columns[field].Name);
                    Add(properties, key + ".descending", index.Descending[field]);
                }
            }

            return new AccessAuditObject("table", table.Name, table.IsLinked ? "linked" : table.Columns.CatalogStatus.ToString().ToLowerInvariant(), properties.ToArray());
        }

        private static AccessAuditObject DescribeQuery(AccessQueryDefinition query) {
            var properties = new List<AccessAuditProperty>();
            Add(properties, "nativeFlags", query.NativeFlags);
            if (query.HasSql) Add(properties, "sqlSha256", DigestText(query.Sql));
            else for (int ordinal = 0; ordinal < query.NativeRecords.Count; ordinal++) {
                Add(properties, Indexed("opaqueRecords", ordinal) + ".sha256", DigestOpaque(query.NativeRecords[ordinal].NativeBytes));
            }
            for (int ordinal = 0; ordinal < query.Parameters.Count; ordinal++) {
                AccessQueryParameter parameter = query.Parameters[ordinal];
                string prefix = Indexed("parameters", ordinal);
                Add(properties, prefix + ".name", parameter.Name);
                Add(properties, prefix + ".nativeType", parameter.NativeType);
            }
            return new AccessAuditObject("query", query.Name, query.HasSql ? "decoded" : "opaque", properties.ToArray());
        }

        private static AccessAuditObject DescribeRelationship(AccessRelationship relationship) {
            var properties = new List<AccessAuditProperty>();
            Add(properties, "nativeFlags", relationship.NativeFlags);
            for (int ordinal = 0; ordinal < relationship.Fields.Count; ordinal++) {
                AccessRelationshipField field = relationship.Fields[ordinal];
                string prefix = Indexed("fields", ordinal);
                Add(properties, prefix + ".parentTable", field.Parent.Table.Name);
                Add(properties, prefix + ".parentColumn", field.Parent.Name);
                Add(properties, prefix + ".childTable", field.Child.Table.Name);
                Add(properties, prefix + ".childColumn", field.Child.Name);
            }
            return new AccessAuditObject("relationship", relationship.Name, "decoded", properties.ToArray());
        }

        private static void AddApplicationObjects(IEnumerable<AccessApplicationObject> items, string kind,
            List<AccessAuditObject> objects, List<AccessAuditReference> references, Dictionary<Guid, AuditIdentity> identities,
            SortedSet<string> diagnostics, Dictionary<AccessDesigner, Dictionary<string, string>> handlers, CancellationToken cancellationToken) {
            foreach (AccessApplicationObject item in items) {
                cancellationToken.ThrowIfCancellationRequested();
                identities.Add(item.Id, new AuditIdentity(kind, item.Name));
                AddDiagnostics(diagnostics, item.Diagnostics);
                var properties = new List<AccessAuditProperty>();
                if (item is AccessDesigner { Definition: { } definition } designer) {
                    handlers.TryGetValue(designer, out var declarations);
                    AddDesigner(definition, "designer", designer, kind, properties, references, declarations, cancellationToken);
                }
                if (item is AccessMacro { Definition: { } macro }) AddActions(properties, "actions", macro);
                foreach (var payload in item.CatalogEntry.NativePayloads.OrderBy(value => value.Key, StringComparer.Ordinal)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    Add(properties, "catalogPayloads." + payload.Key + ".sha256", DigestOpaque(payload.Value));
                }

                // A form or report may have native storage even when its designer is unavailable.
                int ordinal = 0;
                foreach (AccessStorageStream stream in item.Streams.OrderBy(value => value.Path, StringComparer.Ordinal)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    Add(properties, Indexed("nativeStreams", ordinal++) + ".sha256", DigestOpaque(stream.Payload));
                }

                objects.Add(new AccessAuditObject(kind, item.Name, item.HasDefinition ? "decoded" : "opaque", properties.ToArray()));
            }
        }

        private static void AddVbaProject(AccessVbaProjectInfo project, List<AccessAuditObject> objects,
            List<AccessAuditReference> references, CancellationToken cancellationToken) {
            if (project.Name == null && project.References.Count == 0) return;
            string name = project.Name ?? "(VBA project)";
            const string kind = "vba-project";
            var properties = new List<AccessAuditProperty>();
            Add(properties, "codePage", project.CodePage);
            for (int ordinal = 0; ordinal < project.References.Count; ordinal++) {
                cancellationToken.ThrowIfCancellationRequested();
                AccessVbaReferenceInfo reference = project.References[ordinal];
                string member = Indexed("references", ordinal);
                string? label = reference.Name.Length > 0 && reference.Name.All(character => char.IsLetterOrDigit(character) || character == '_')
                    ? reference.Name : null;
                Add(properties, member + ".name", label);
                if (label == null) Add(properties, member + ".nameSha256", DigestText(reference.Name));
                Add(properties, member + ".nativeKind", reference.NativeKind);
                string? libraryHash = DigestText(reference.LibraryId);
                Add(properties, member + ".libraryIdSha256", libraryHash);
                references.Add(new AccessAuditReference(kind, name, "vba-library", "unresolved", "vba-library", label, null, member, libraryHash));
            }
            objects.Add(new AccessAuditObject(kind, name, project.CatalogStatus.ToString().ToLowerInvariant(), properties.ToArray()));
        }

        private static void AddDesigner(AccessDesignerNode node, string path, AccessDesigner item, string kind,
            List<AccessAuditProperty> properties, List<AccessAuditReference> references,
            Dictionary<string, string>? declarations, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            Add(properties, path + ".nativeKind", node.NativeKind);
            Add(properties, path + ".name", node.Name);
            Add(properties, path + ".width", node.WidthTwips);
            Add(properties, path + ".height", node.HeightTwips);
            Add(properties, path + ".captionSha256", DigestText(node.Caption));
            Add(properties, path + ".recordSourceSha256", DigestText(node.RecordSource));
            Add(properties, path + ".controlSourceSha256", DigestText(node.ControlSource));
            Add(properties, path + ".rowSourceSha256", DigestText(node.RowSource));
            bool hasClickPayload = node.Properties.Any(p => p.NativeCode == 491);
            if (hasClickPayload && !node.EventBindings.Any(e => e.Kind == AccessEventKind.Click))
                AddEmbeddedBinding(node, null, path + ".events.Click", kind, item.Name, properties, references);
            foreach (AccessDesignerEvent binding in node.EventBindings.OrderBy(value => value.Kind.ToString(), StringComparer.Ordinal)) {
                string member = path + ".events." + binding.Kind;
                Add(properties, member + ".sha256", DigestText(binding.Expression));
                if (binding.Expression.Equals("[Embedded Macro]", StringComparison.OrdinalIgnoreCase) ||
                    (binding.Kind == AccessEventKind.Click && hasClickPayload)) {
                    AddEmbeddedBinding(node, binding, member, kind, item.Name, properties, references);
                    continue;
                }
                if (binding.Expression.Equals("[Event Procedure]", StringComparison.OrdinalIgnoreCase)) {
                    string status = ProcedureStatus(node, binding.Kind, declarations);
                    Add(properties, member + ".procedureStatus", status);
                    bool matched = status == "matched";
                    references.Add(new AccessAuditReference(kind, item.Name, "event-binding", matched ? "resolved" : "unresolved",
                        "vba-module", matched ? item.VbaClassName : null, null, member));
                    continue;
                }
                var macro = item.Document.Macros.ResolveBinding(binding.Expression);
                references.Add(macro == null
                    ? new AccessAuditReference(kind, item.Name, "event-binding", "unresolved", null, null, null, member)
                    : new AccessAuditReference(kind, item.Name, "event-binding", "resolved", "macro", macro.Name, null, member));
            }
            for (int index = 0; index < node.Children.Count; index++) {
                AddDesigner(node.Children[index], path + "." + Indexed("children", index), item, kind, properties, references, declarations, cancellationToken);
            }
        }

        private static string ProcedureStatus(AccessDesignerNode node, AccessEventKind kind, Dictionary<string, string>? declarations) {
            if (declarations == null) return "unverified";
            string expected;
            try {
                ushort code = AccessNativeDesigner.EventCode(kind, node.NativeKind is 150 or 151 ? null : node.Name);
                expected = AccessNativeDesigner.LayoutProcedure(node, code);
            } catch (Exception ex) when (ex is NotSupportedException or ArgumentException) {
                return "unverified";
            }
            if (!declarations.TryGetValue(expected.Substring(0, expected.IndexOf('(')), out var declaration)) return "missing";
            return expected.Equals(declaration, StringComparison.OrdinalIgnoreCase) ? "matched" : "signature-mismatch";
        }

        private static void Add(List<AccessAuditProperty> properties, string name, object? value) {
            if (value == null) return;
            properties.Add(new AccessAuditProperty(name, Convert.ToString(value, CultureInfo.InvariantCulture)));
        }

        private static void AddDiagnostics(SortedSet<string> codes, IReadOnlyList<OfficeDiagnostic> diagnostics) {
            foreach (OfficeDiagnostic diagnostic in diagnostics) codes.Add(diagnostic.Code);
        }

        private static AccessAuditReference[] SortReferences(IEnumerable<AccessAuditReference> references) => references.Distinct(AccessAuditReferenceComparer.Instance)
            .OrderBy(item => item.SourceKind, StringComparer.Ordinal).ThenBy(item => item.SourceName, StringComparer.Ordinal)
            .ThenBy(item => item.Kind, StringComparer.Ordinal).ThenBy(item => item.Status, StringComparer.Ordinal)
            .ThenBy(item => item.TargetKind, StringComparer.Ordinal).ThenBy(item => item.TargetName, StringComparer.Ordinal)
            .ThenBy(item => item.TargetTable, StringComparer.Ordinal).ThenBy(item => item.SourceMember, StringComparer.Ordinal)
            .ThenBy(item => item.UnresolvedSha256, StringComparer.Ordinal).ToArray();

        private static string Indexed(string name, int ordinal) => name + "[" + ordinal.ToString(CultureInfo.InvariantCulture) + "]";

        private static string? DigestText(string? value) => value == null ? null : Digest(Encoding.UTF8.GetBytes(value));
        private static string? DigestOpaque(AccessOpaqueValue? value) => value == null ? null : Digest(value.GetBytes());
        private static string Digest(byte[] bytes) {
            using var hash = SHA256.Create();
            return FormatHash(hash.ComputeHash(bytes));
        }

        private static string FormatHash(byte[] bytes) => BitConverter.ToString(bytes).Replace("-", string.Empty).ToLowerInvariant();
        private sealed record AuditIdentity(string Kind, string Name, string? Table = null);
    }
}
