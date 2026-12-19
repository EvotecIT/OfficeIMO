using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using System.Globalization;
using System.Security;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const int QueryConnectionMarkup = OfficeXmlNamespaces.SpreadsheetML;
        private readonly HashSet<uint> _authoredQueryConnectionIds = new HashSet<uint>();
        private readonly HashSet<ExcelPartRef> _authoredQueryTableParts = new HashSet<ExcelPartRef>();
        private readonly Dictionary<string, long> _queryBindingGenerations = new(StringComparer.Ordinal);
        private long _nextQueryBindingGeneration;

        /// <summary>Creates a native query-backed worksheet table without executing its command.</summary>
        public ExcelQueryBackedTableInfo AddQueryBackedTable(ExcelQueryBackedTableOptions options) {
            ArgumentNullException.ThrowIfNull(options);
            if (string.IsNullOrWhiteSpace(options.ConnectionName)) throw new ArgumentNullException(nameof(options.ConnectionName));
            if (string.IsNullOrWhiteSpace(options.WorksheetName)) throw new ArgumentNullException(nameof(options.WorksheetName));
            if (string.IsNullOrWhiteSpace(options.TableName)) throw new ArgumentNullException(nameof(options.TableName));
            string[] columns = ValidateQueryColumns(options.ColumnNames);
            (int row, int column) = ExcelA1.ParseCellRef(options.StartCell);
            if (row < 1 || column < 1 || column + columns.Length - 1 > 16_384) {
                throw new ArgumentOutOfRangeException(nameof(options.StartCell));
            }
            string connectionName = options.ConnectionName.Trim();
            string requestedTableName = options.TableName.Trim();

            ExcelSheet sheet = this[options.WorksheetName];
            string range = ExcelA1.CellReference(row, column) + ":" + ExcelA1.CellReference(row, column + columns.Length - 1);
            string? tableName = null;
            uint connectionId = 0U;
            ExcelPartRef authoredQueryPart = default;
            Locking.ExecuteWrite(EnsureLock(), () => {
                sheet.ApplyTransactionalMutation(_ => {
                    if (HasQueryBackedTableNameConflict(connectionName, requestedTableName)) {
                        throw new InvalidOperationException("Query connection and table names must be unique.");
                    }
                    for (int index = 0; index < columns.Length; index++) {
                        sheet.CellValue(row, column + index, columns[index]);
                    }
                    tableName = sheet.AddTableAndGetName(
                        range,
                        hasHeaderRow: true,
                        requestedTableName,
                        ExcelTableStyle.TableStyleMedium2,
                        includeAutoFilter: true,
                        validationMode: ExcelTableNameValidationMode.Strict,
                        headerNames: columns);

                    connectionId = GetNextPowerQueryConnectionId();
                    OfficeXmlNode connection = CreateNativeQueryConnection(
                        connectionId,
                        connectionName,
                        options.Description,
                        options.CommandText,
                        options.RefreshOnOpen);
                    AppendNativeQueryConnection(connection);

                    ExcelPartRef tablePart = ExcelPartRef.Worksheet(sheet).PartsOfKind(ExcelPartKind.Table).Single(part =>
                        string.Equals(part.Root.Attribute("name") ?? part.Root.Attribute("displayName"), tableName, StringComparison.OrdinalIgnoreCase));
                    authoredQueryPart = tablePart.AddNewPart(ExcelPartKind.QueryTable);
                    OfficeXmlNode query = CreateNativeQueryTable(tableName!, connectionId,
                        tablePart.Root.Child(OfficeXmlNamespaces.SpreadsheetML, "tableColumns"), columns);
                    authoredQueryPart.Feed(query.OuterXmlPreservingMarkup());
                    return columns.Length;
                }, new ExcelMutationPlanOptions(), CancellationToken.None);
                _authoredQueryConnectionIds.Add(connectionId);
                _authoredQueryTableParts.Add(authoredQueryPart);
                _queryBindingGenerations[authoredQueryPart.Name] = ++_nextQueryBindingGeneration;
                MarkMetadataPartChanged();
            });

            return new ExcelQueryBackedTableInfo(
                connectionId,
                connectionName,
                options.CommandText ?? string.Empty,
                sheet.Name,
                tableName!,
                range,
                imported: false);
        }

        private bool HasQueryBackedTableNameConflict(string connectionName, string tableName) {
            IReadOnlyDictionary<uint, (string Name, string Command)> connections = ReadNativeQueryConnections();
            if (connections.Values.Any(connection =>
                string.Equals(connection.Name, connectionName, StringComparison.OrdinalIgnoreCase))) {
                return true;
            }
            foreach (ExcelPartRef worksheetPart in ExcelPartRef.WorksheetParts(this)) {
                foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                    OfficeXmlNode table = tablePart.Root;
                    ExcelPartRef queryPart = ExcelPackageQueryTableParts.ForOwner(tablePart).FirstOrDefault();
                    if (table.IsNone
                        || queryPart.Root.UInt32Attribute("connectionId") is not uint connectionId
                        || !connections.ContainsKey(connectionId)) {
                        continue;
                    }

                    string existingTableName = table.Attribute("name") ?? table.Attribute("displayName") ?? string.Empty;
                    if (string.Equals(existingTableName, tableName, StringComparison.OrdinalIgnoreCase)) {
                        return true;
                    }
                }
            }
            return false;
        }

        /// <summary>Lists query-backed worksheet tables that have a resolvable native query-table relationship.</summary>
        public IReadOnlyList<ExcelQueryBackedTableInfo> GetQueryBackedTables() =>
            ReadQueryBindings().Select(binding => binding.Info).ToArray();

        private readonly record struct QueryBinding(ExcelQueryBackedTableInfo Info, string PartName, long Generation);

        private long GetQueryBindingGeneration(string partName) =>
            _queryBindingGenerations.TryGetValue(partName, out long generation) ? generation : 0;

        private QueryBinding[] ReadQueryBindings() {
            return ExecuteReadAfterMaterializing(() => {
                IReadOnlyDictionary<uint, (string Name, string Command)> connections = ReadNativeQueryConnections();
                var results = new List<QueryBinding>();
                foreach (ExcelSheet sheet in BuildSheetsWithoutCaching()) {
                    foreach (ExcelPartRef tablePart in ExcelPartRef.Worksheet(sheet).PartsOfKind(ExcelPartKind.Table)) {
                        OfficeXmlNode table = tablePart.Root;
                        if (table.IsNone) continue;
                        ExcelPartRef queryPart = ExcelPackageQueryTableParts.ForOwner(tablePart).FirstOrDefault();
                        if (queryPart.Root.UInt32Attribute("connectionId") is not uint connectionId) continue;
                        if (!connections.TryGetValue(connectionId, out var connection)) continue;
                        string tableName = table.Attribute("name") ?? table.Attribute("displayName") ?? string.Empty;
                        var info = new ExcelQueryBackedTableInfo(
                            connectionId,
                            connection.Name ?? string.Empty,
                            connection.Command ?? string.Empty,
                            sheet.Name,
                            tableName,
                            table.Attribute("ref") ?? string.Empty,
                            imported: !_authoredQueryTableParts.Contains(queryPart));
                        results.Add(new QueryBinding(info, queryPart.Name, GetQueryBindingGeneration(queryPart.Name)));
                    }
                }
                return results.OrderBy(item => item.Info.WorksheetName, StringComparer.OrdinalIgnoreCase)
                    .ThenBy(item => item.Info.TableName, StringComparer.OrdinalIgnoreCase)
                    .ToArray();
            });
        }

        /// <summary>Executes one query through an explicit caller host and atomically replaces its owned table data.</summary>
        public async Task<ExcelQueryRefreshResult> RefreshQueryAsync(
            string connectionOrTableName,
            IExcelQueryExecutionHost host,
            ExcelQueryExecutionPolicy policy,
            CancellationToken cancellationToken = default) {
            if (string.IsNullOrWhiteSpace(connectionOrTableName)) throw new ArgumentNullException(nameof(connectionOrTableName));
            ArgumentNullException.ThrowIfNull(host);
            ExcelQueryExecutionPolicy effectivePolicy = SnapshotQueryExecutionPolicy(policy);
            ValidateQueryExecutionPolicy(effectivePolicy);
            QueryBinding[] matches = ReadQueryBindings().Where(item =>
                string.Equals(item.Info.ConnectionName, connectionOrTableName.Trim(), StringComparison.OrdinalIgnoreCase)
                || string.Equals(item.Info.TableName, connectionOrTableName.Trim(), StringComparison.OrdinalIgnoreCase)).ToArray();
            if (matches.Length == 0) throw new InvalidOperationException($"Query-backed table '{connectionOrTableName}' was not found.");
            if (matches.Length > 1) throw new InvalidOperationException(
                $"Query-backed table or connection '{connectionOrTableName}' is ambiguous; use a unique table name.");
            return await RefreshQuerySourceAsync(matches[0], host, effectivePolicy, cancellationToken).ConfigureAwait(false);
        }

        private async Task<ExcelQueryRefreshResult> RefreshQuerySourceAsync(
            QueryBinding binding,
            IExcelQueryExecutionHost host,
            ExcelQueryExecutionPolicy effectivePolicy,
            CancellationToken cancellationToken) {
            ExcelQueryBackedTableInfo source = binding.Info;
            if (source.IsImported && !effectivePolicy.AllowImportedCommands) {
                throw new SecurityException("Execution of commands loaded from an imported workbook is disabled by policy.");
            }

            cancellationToken.ThrowIfCancellationRequested();
            Locking.ExecuteRead(EnsureLock(), () => ValidateQueryBinding(binding));
            var request = new ExcelQueryExecutionRequest(
                source.ConnectionId,
                source.ConnectionName,
                source.CommandText,
                source.WorksheetName,
                source.TableName,
                source.IsImported,
                SnapshotQueryExecutionPolicy(effectivePolicy));
            ExcelQueryExecutionResult result = await host.ExecuteAsync(request, cancellationToken).ConfigureAwait(false)
                ?? throw new InvalidDataException("The query host returned no result.");
            MaterializedQueryResult materialized = MaterializeQueryResult(result, effectivePolicy, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();

            return Locking.ExecuteWrite(EnsureLock(), () => {
                var (sheet, queryPart) = ValidateQueryBinding(binding);
                string updatedRange = sheet.ReplaceQueryBackedTableData(
                    source.TableName,
                    source.ConnectionId,
                    queryPart,
                    materialized.Columns,
                    materialized.Rows,
                    cancellationToken);
                MarkMetadataPartChanged();
                var refreshed = new ExcelQueryBackedTableInfo(source.ConnectionId, source.ConnectionName,
                    source.CommandText, source.WorksheetName, source.TableName, updatedRange, source.IsImported);
                return new ExcelQueryRefreshResult(refreshed, materialized.Rows.Count, materialized.Columns.Length, updatedRange);
            });
        }

        private (ExcelSheet Sheet, ExcelPartRef QueryPart) ValidateQueryBinding(QueryBinding binding, string operation = "refresh") {
            ExcelQueryBackedTableInfo source = binding.Info;
            string changedMessage = $"Query-backed table '{source.TableName}' changed during {operation}.";
            if (!ReadNativeQueryConnections().TryGetValue(source.ConnectionId, out var connection)
                || connection.Name != source.ConnectionName || connection.Command != source.CommandText
                || GetQueryBindingGeneration(binding.PartName) != binding.Generation) {
                throw new InvalidOperationException(changedMessage);
            }
            ExcelSheet? sheet = GetSheetsForLockedOperation().FirstOrDefault(item => item.Name == source.WorksheetName);
            if (sheet == null) throw new InvalidOperationException(changedMessage);
            var (_, queryPart) = sheet.FindQueryBinding(source.TableName, source.ConnectionId, changedMessage);
            if (queryPart.Name != binding.PartName) throw new InvalidOperationException(changedMessage);
            return (sheet, queryPart);
        }

        /// <summary>Refreshes all query-backed tables sequentially through one explicit caller host and policy.</summary>
        public async Task<IReadOnlyList<ExcelQueryRefreshResult>> RefreshQueriesAsync(
            IExcelQueryExecutionHost host,
            ExcelQueryExecutionPolicy policy,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(host);
            ExcelQueryExecutionPolicy effectivePolicy = SnapshotQueryExecutionPolicy(policy);
            ValidateQueryExecutionPolicy(effectivePolicy);
            QueryBinding[] sources = ReadQueryBindings();
            var results = new List<ExcelQueryRefreshResult>(sources.Length);
            foreach (QueryBinding source in sources) {
                cancellationToken.ThrowIfCancellationRequested();
                results.Add(await RefreshQuerySourceAsync(
                    source,
                    host,
                    SnapshotQueryExecutionPolicy(effectivePolicy),
                    cancellationToken).ConfigureAwait(false));
            }
            return results;
        }

        /// <summary>Detaches a query binding and removes its unused OfficeIMO-owned connection, optionally converting the table to a normal cell range.</summary>
        public bool RemoveQueryBackedTable(string connectionOrTableName, bool preserveTable = true) {
            if (string.IsNullOrWhiteSpace(connectionOrTableName)) throw new ArgumentNullException(nameof(connectionOrTableName));
            string name = connectionOrTableName.Trim();
            QueryBinding[] matches = ReadQueryBindings().Where(item =>
                string.Equals(item.Info.ConnectionName, name, StringComparison.OrdinalIgnoreCase)
                || string.Equals(item.Info.TableName, name, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (matches.Length == 0) return false;
            if (matches.Length > 1) throw new InvalidOperationException(
                $"Query-backed table or connection '{connectionOrTableName}' is ambiguous; use a unique table name.");
            QueryBinding binding = matches[0];
            ExcelQueryBackedTableInfo source = binding.Info;
            return Locking.ExecuteWrite(EnsureLock(), () => {
                var (sheet, _) = ValidateQueryBinding(binding, operation: "removal");
                sheet.RemoveQueryBackedTableBinding(source.TableName, source.ConnectionId, preserveTable);

                _queryBindingGenerations.Remove(binding.PartName);
                RemoveUnusedAuthoredQueryConnections(new[] { source.ConnectionId });
                MarkMetadataPartChanged();
                return true;
            });
        }

        internal IReadOnlyList<uint> GetWorksheetQueryConnectionIds(ExcelPartRef worksheet) {
            var result = new HashSet<uint>();
            foreach (ExcelPartRef queryPart in ExcelPackageQueryTableParts.Enumerate(worksheet)) {
                if (ExcelPackageQueryTableParts.ReadConnectionMarkup(queryPart).UInt32Attribute("connectionId") is uint connectionId) result.Add(connectionId);
            }
            foreach (ExcelPartRef tablePart in worksheet.PartsOfKind(ExcelPartKind.Table)) {
                if (tablePart.Root.UInt32Attribute("connectionId") is uint connectionId) result.Add(connectionId);
            }
            foreach (OfficeXmlNode cell in SingleCellTables(worksheet)) {
                if (cell.UInt32Attribute("connectionId") is uint connectionId) result.Add(connectionId);
            }
            return result.ToArray();
        }

        private static OfficeXmlNode.ChildList SingleCellTables(ExcelPartRef worksheet) =>
            worksheet.FirstPartOfKind(ExcelPartKind.SingleCellTable).Root.Children(QueryConnectionMarkup, "singleXmlCell");

        internal void RemoveUnusedAuthoredQueryConnections(IEnumerable<uint> connectionIds) {
            bool changed = false;
            foreach (uint connectionId in connectionIds.Distinct()) {
                if (!_authoredQueryConnectionIds.Contains(connectionId)
                    || IsNativeConnectionReferenced(connectionId)) continue;
                RemoveNativeQueryConnection(connectionId);
                _authoredQueryConnectionIds.Remove(connectionId);
                changed = true;
            }
            if (!changed) return;
            MarkMetadataPartChanged();
        }

        private void AppendNativeQueryConnection(OfficeXmlNode connection) {
            ExcelPartRef part = GetWorkbookConnectionPart();
            bool create = part.IsNone;
            if (create) part = ExcelPartRef.Workbook(this).AddNewPart(ExcelPartKind.Connections);

            if (part.Kind == ExcelPartKind.Connections) {
                OfficeXmlNode connections = create ? default : part.Root;
                if (connections.IsNone) {
                    var tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), QueryConnectionMarkup, "connections");
                    connections = new OfficeXmlNode(tree, tree.Root);
                    connections.Append(connection);
                    part.FeedMetadata(Encoding.UTF8.GetString(connections.OuterXmlPreservingMarkup()));
                } else {
                    connections.Append(connection);
                    part.SaveRoot();
                }
                return;
            }

            XDocument document = XDocument.Parse(ReadConnectionPartText(part), LoadOptions.PreserveWhitespace);
            XElement? root = document.Root;
            if (root == null || !IsNativeQueryConnectionRoot(root))
                throw new InvalidDataException("Authoring a query requires a SpreadsheetML connections part.");
            XElement added = XElement.Parse(Encoding.UTF8.GetString(connection.OuterXmlPreservingMarkup()));
            if (added.Name.Namespace != root.Name.Namespace) {
                foreach (XElement element in added.DescendantsAndSelf()) element.Name = root.Name.Namespace + element.Name.LocalName;
            }
            root.Add(added);
            part.FeedMetadata(document.ToString(SaveOptions.DisableFormatting));
        }

        private void RemoveNativeQueryConnection(uint connectionId) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            foreach (ExcelPartRef part in EnumerateWorkbookConnectionParts().ToArray()) {
                if (part.Kind == ExcelPartKind.Connections) {
                    OfficeXmlNode connections = part.Root;
                    foreach (OfficeXmlNode node in connections.Children(QueryConnectionMarkup, "connection")) {
                        if (node.UInt32Attribute("id") != connectionId) continue;
                        node.Remove();
                        if (connections.Child(QueryConnectionMarkup, "connection").Exists) part.SaveRoot();
                        else workbook.DeletePart(part);
                        break;
                    }
                    continue;
                }

                try {
                    XDocument document = XDocument.Parse(ReadConnectionPartText(part), LoadOptions.PreserveWhitespace);
                    XElement[] matches = NativeQueryConnectionElements(document)
                        .Where(element => uint.TryParse(element.Attribute("id")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out uint id)
                            && id == connectionId)
                        .ToArray();
                    if (matches.Length == 0) continue;
                    foreach (XElement match in matches) match.Remove();
                    part.FeedMetadata(document.ToString(SaveOptions.DisableFormatting));
                } catch (Exception exception) when (exception is InvalidDataException or IOException or XmlException) {
                    // Preserve unreadable caller-owned metadata instead of mutating it.
                }
            }
        }

        private bool IsNativeConnectionReferenced(uint connectionId) {
            foreach (ExcelPartRef worksheet in ExcelPartRef.WorksheetParts(this)) {
                if (GetWorksheetQueryConnectionIds(worksheet).Contains(connectionId)) return true;
            }
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            foreach (ExcelPartRef pivot in workbook.PartsOfKind(ExcelPartKind.PivotCacheDefinition)) {
                if (pivot.ReadPivotRoot().Child(QueryConnectionMarkup, "cacheSource").UInt32Attribute("connectionId") == connectionId) return true;
            }
            return workbook.FirstPartOfKind(ExcelPartKind.CustomXmlMappings).Root
                .Descendants(QueryConnectionMarkup, "DataBinding").Any(binding => binding.UInt32Attribute("connectionId") == connectionId);
        }

        private static void ValidateQueryExecutionPolicy(ExcelQueryExecutionPolicy policy) {
            ArgumentNullException.ThrowIfNull(policy);
            if (!policy.AllowExecution) throw new SecurityException("Query execution must be enabled explicitly by policy.");
            if (policy.MaxRows < 0 || policy.MaxColumns < 1 || policy.MaxCells < 0 || policy.MaxCharacters < 0) {
                throw new ArgumentOutOfRangeException(nameof(policy), "Query execution budgets must be non-negative and allow at least one column.");
            }
        }

        private static ExcelQueryExecutionPolicy SnapshotQueryExecutionPolicy(ExcelQueryExecutionPolicy policy) {
            ArgumentNullException.ThrowIfNull(policy);
            return new ExcelQueryExecutionPolicy {
                AllowExecution = policy.AllowExecution,
                AllowImportedCommands = policy.AllowImportedCommands,
                MaxRows = policy.MaxRows,
                MaxColumns = policy.MaxColumns,
                MaxCells = policy.MaxCells,
                MaxCharacters = policy.MaxCharacters
            };
        }

        private MaterializedQueryResult MaterializeQueryResult(
            ExcelQueryExecutionResult result,
            ExcelQueryExecutionPolicy policy,
            CancellationToken cancellationToken) {
            string[] columns = ValidateQueryColumns(result.ColumnNames);
            if (columns.Length > policy.MaxColumns) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxColumns", policy.MaxColumns, message: $"Query result exceeds MaxColumns ({policy.MaxColumns}).");
            }
            long characters = columns.Sum(column => (long)column.Length);
            if (characters > policy.MaxCharacters) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxCharacters", policy.MaxCharacters, message: $"Query result exceeds MaxCharacters ({policy.MaxCharacters}).");
            }
            var rows = new List<object?[]>();
            foreach (IReadOnlyList<object?> row in result.Rows) {
                cancellationToken.ThrowIfCancellationRequested();
                if (rows.Count >= policy.MaxRows) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxRows", policy.MaxRows, message: $"Query result exceeds MaxRows ({policy.MaxRows}).");
                }
                if (row == null || row.Count != columns.Length) {
                    throw new InvalidDataException("Every query result row must match the declared column count.");
                }
                long nextCellCount = checked((long)(rows.Count + 1) * columns.Length);
                if (nextCellCount > policy.MaxCells) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxCells", policy.MaxCells, message: $"Query result exceeds MaxCells ({policy.MaxCells}).");
                }
                var values = new object?[columns.Length];
                for (int index = 0; index < columns.Length; index++) {
                    object? value = NormalizeQueryCellValue(row[index]);
                    if (value is string text) {
                        if (text.Length > 32_767) {
                            throw new InvalidDataException("Query result cell text exceeds Excel's 32,767-character limit.");
                        }
                        characters = checked(characters + text.Length);
                        if (characters > policy.MaxCharacters) {
                            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxCharacters", policy.MaxCharacters, message: $"Query result exceeds MaxCharacters ({policy.MaxCharacters}).");
                        }
                    }
                    values[index] = value;
                }
                rows.Add(values);
            }
            return new MaterializedQueryResult(columns, rows);
        }

        private object? NormalizeQueryCellValue(object? value) {
            if (value == null || value == DBNull.Value) return null;
            switch (value) {
                case double number when double.IsNaN(number) || double.IsInfinity(number):
                    throw new InvalidDataException("Query result contains a non-finite floating-point value.");
                case float number when float.IsNaN(number) || float.IsInfinity(number):
                    throw new InvalidDataException("Query result contains a non-finite floating-point value.");
                case string:
                case double:
                case float:
                case decimal:
                case int:
                case long:
                case short:
                case uint:
                case ulong:
                case ushort:
                case byte:
                case sbyte:
                case bool:
                case DateTime:
                case TimeSpan:
                    return value;
                case DateTimeOffset dateTimeOffset:
                    return CoerceValueHelper.TryConvertDateTimeOffset(
                        dateTimeOffset,
                        EffectiveDateTimeOffsetWriteStrategy,
                        DateSystem,
                        out DateTime converted,
                        out _)
                            ? converted
                            : CoerceValueHelper.FormatDateTimeOffsetText(dateTimeOffset);
#if NET6_0_OR_GREATER
                case DateOnly:
                case TimeOnly:
                    return value;
#endif
                case Guid guid:
                    return guid.ToString("D");
                case char character:
                    return character.ToString();
                default:
                    throw new InvalidDataException(
                        $"Query result value type '{value.GetType().FullName}' is not a supported Excel cell scalar.");
            }
        }

        private static string[] ValidateQueryColumns(IReadOnlyList<string> columnNames) {
            if (columnNames == null || columnNames.Count == 0) {
                throw new ArgumentException("A query-backed table requires at least one column.", nameof(columnNames));
            }
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var columns = new string[columnNames.Count];
            for (int index = 0; index < columnNames.Count; index++) {
                string name = columnNames[index]?.Trim() ?? string.Empty;
                if (name.Length == 0) throw new ArgumentException($"Query column {index + 1} has no name.", nameof(columnNames));
                if (name.Length > 32_767) throw new ArgumentException($"Query column {index + 1} exceeds Excel's cell-text limit.", nameof(columnNames));
                try {
                    XmlConvert.VerifyXmlChars(name);
                } catch (XmlException exception) {
                    throw new ArgumentException($"Query column {index + 1} contains characters that are invalid in XML.", nameof(columnNames), exception);
                }
                if (!used.Add(name)) throw new ArgumentException($"Query column '{name}' is duplicated.", nameof(columnNames));
                columns[index] = name;
            }
            return columns;
        }

        private IReadOnlyDictionary<uint, (string Name, string Command)> ReadNativeQueryConnections() {
            var result = new Dictionary<uint, (string Name, string Command)>();
            var ambiguous = new HashSet<uint>();
            foreach (ExcelPartRef part in EnumerateWorkbookConnectionParts()) {
                try {
                    XDocument xml = XDocument.Parse(ReadConnectionPartText(part));
                    foreach (XElement connection in NativeQueryConnectionElements(xml)) {
                        if (!uint.TryParse(connection.Attribute("id")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out uint id)
                            || ambiguous.Contains(id)) continue;
                        if (result.ContainsKey(id)) {
                            result.Remove(id);
                            ambiguous.Add(id);
                            continue;
                        }
                        string name = connection.Attribute("name")?.Value ?? string.Empty;
                        XElement? database = connection.Element(connection.Name.Namespace + "dbPr");
                        result.Add(id, (name, database?.Attribute("command")?.Value ?? string.Empty));
                    }
                } catch (Exception exception) when (exception is InvalidDataException or IOException or XmlException) {
                    // Caller-supplied extended metadata may not be a parseable connection document.
                }
            }
            return result;
        }

        private static IEnumerable<XElement> NativeQueryConnectionElements(XDocument document) {
            XElement? root = document.Root;
            return root != null && IsNativeQueryConnectionRoot(root)
                ? root.Elements(root.Name.Namespace + "connection") : Enumerable.Empty<XElement>();
        }

        private static bool IsNativeQueryConnectionRoot(XElement? root) => root != null && root.Name.LocalName == "connections"
            && OfficeXmlNamespaces.TryGetKnownId(root.Name.NamespaceName, out int ns) && ns == QueryConnectionMarkup;

        private static OfficeXmlNode CreateNativeQueryConnection(
            uint connectionId,
            string name,
            string? description,
            string? commandText,
            bool refreshOnOpen) {
            var tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), QueryConnectionMarkup, "connection");
            var connection = new OfficeXmlNode(tree, tree.Root);
            connection.SetUInt32Attribute("id", connectionId);
            connection.SetAttribute("name", name);
            connection.SetUInt32Attribute("type", 5U);
            connection.SetUInt32Attribute("refreshedVersion", 7);
            connection.SetBooleanAttribute("refreshOnLoad", refreshOnOpen);
            if (!string.IsNullOrWhiteSpace(description)) connection.SetAttribute("description", description!.Trim());
            if (!string.IsNullOrWhiteSpace(commandText)) {
                OfficeXmlNode database = connection.Append(connection.CreateElement(QueryConnectionMarkup, "dbPr"));
                database.SetAttribute("connection", "Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=" + name + ";Extended Properties=\"\"");
                database.SetAttribute("command", commandText);
                database.SetUInt32Attribute("commandType", 1U);
            }
            return connection;
        }

        private static OfficeXmlNode CreateNativeQueryTable(string tableName, uint connectionId,
            OfficeXmlNode tableColumns, IReadOnlyList<string> columnNames) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            var tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), spreadsheet, "queryTable");
            var query = new OfficeXmlNode(tree, tree.Root);
            query.SetAttribute("name", tableName);
            query.SetUInt32Attribute("connectionId", connectionId);
            query.SetUInt32Attribute("autoFormatId", 16U);
            foreach (string format in new[] {
                "applyNumberFormats", "applyBorderFormats", "applyFontFormats", "applyPatternFormats",
                "applyAlignmentFormats", "applyWidthHeightFormats"
            }) query.SetBooleanAttribute(format, false);
            SynchronizeNativeQueryFields(query, tableColumns, columnNames);
            return query;
        }

        internal static void SynchronizeNativeQueryFields(
            OfficeXmlNode queryTable,
            OfficeXmlNode tableColumns,
            IReadOnlyList<string> columnNames) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode refresh = queryTable.Child(spreadsheet, "queryTableRefresh");
            if (refresh.IsNone) {
                refresh = queryTable.CreateElement(spreadsheet, "queryTableRefresh");
                refresh.SetUInt32Attribute("minimumVersion", 0U);
                refresh.SetUInt32Attribute("nextId", 1U);
                refresh = queryTable.InsertBefore(refresh, queryTable.Child(spreadsheet, "extLst"));
            }

            OfficeXmlNode fields = refresh.GetOrPrependChild(spreadsheet, "queryTableFields");
            var existing = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode field in fields.Children(spreadsheet, "queryTableField")) existing.Add(field);
            var columns = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode column in tableColumns.Children(spreadsheet, "tableColumn")) columns.Add(column);
            uint nextId = existing.Select(field => ReadQueryFieldId(field, "id") ?? 0U).DefaultIfEmpty(0U).Max() + 1U;
            var usedIds = new HashSet<uint>();
            OfficeXmlNode terminal = fields.LastChild;
            if (!terminal.Is(spreadsheet, "extLst")) terminal = default;
            for (int index = 0; index < columnNames.Count; index++) {
                OfficeXmlNode field = index < existing.Count
                    ? existing[index]
                    : fields.InsertBefore(fields.CreateElement(spreadsheet, "queryTableField"), terminal);
                uint fieldId = ReadQueryFieldId(field, "id") is uint candidate && candidate > 0U && usedIds.Add(candidate)
                    ? candidate
                    : nextId++;
                usedIds.Add(fieldId);
                field.SetUInt32Attribute("id", fieldId);
                field.SetAttribute("name", Utilities.ExcelSanitizer.EncodeTableColumnName(columnNames[index]));
                field.SetUInt32Attribute("tableColumnId", ReadQueryFieldId(columns[index], "id") ?? (uint)(index + 1));
                columns[index].SetUInt32Attribute("queryTableFieldId", fieldId);
            }
            for (int index = existing.Count - 1; index >= columnNames.Count; index--) existing[index].Remove();
            fields.SetUInt32Attribute("count", (uint)columnNames.Count);
            refresh.SetUInt32Attribute("nextId", usedIds.Count == 0 ? 1U : usedIds.Max() + 1U);
        }

        private static uint? ReadQueryFieldId(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string text ? System.Xml.XmlConvert.ToUInt32(text) : null;

        private sealed class MaterializedQueryResult {
            internal MaterializedQueryResult(string[] columns, List<object?[]> rows) {
                Columns = columns;
                Rows = rows;
            }

            internal string[] Columns { get; }
            internal List<object?[]> Rows { get; }
        }
    }
}
