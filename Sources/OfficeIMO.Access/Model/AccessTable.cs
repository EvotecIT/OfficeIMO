namespace OfficeIMO.Access {
    /// <summary>Field types reached by the in-memory foundation examples. Native field decoding is separately qualified.</summary>
    public enum AccessDataType {
        /// <summary>Engine-generated integer; omission does not allocate a value in the model.</summary>
        AutoNumber,
        /// <summary>Signed 32-bit integer.</summary>
        Int32,
        /// <summary>Unicode text with a declared maximum length.</summary>
        ShortText,
        /// <summary>Long Unicode text.</summary>
        LongText,
        /// <summary>Currency represented by Decimal with four fractional digits.</summary>
        Currency,
        /// <summary>64-bit floating-point value.</summary>
        Double,
        /// <summary>Date/time value without implicit timezone conversion.</summary>
        DateTime,
        /// <summary>Boolean value.</summary>
        Boolean,
        /// <summary>128-bit identifier.</summary>
        Guid,
        /// <summary>Binary data. Values are copied at the model boundary.</summary>
        Binary,
        /// <summary>Unsigned 8-bit integer.</summary>
        Byte,
        /// <summary>Signed 16-bit integer.</summary>
        Int16,
        /// <summary>32-bit floating-point value.</summary>
        Single,
        /// <summary>Fixed-precision decimal value. Values beyond CLR Decimal retain an exact numeric representation.</summary>
        Decimal,
        /// <summary>Signed 64-bit Large Number.</summary>
        Int64,
        /// <summary>Structured native complex value, such as an attachment or multivalued field.</summary>
        Complex,
        /// <summary>Extended native date/time whose precision is retained explicitly.</summary>
        ExtendedDateTime,
        /// <summary>Unqualified native field; exact field bytes are retained as an opaque value.</summary>
        Unknown
    }

    /// <summary>Input field values. A missing key differs from an explicit null.</summary>
    public sealed class AccessRowValues : Dictionary<string, object?> {
        /// <summary>Creates a case-insensitive Access field-value map.</summary>
        public AccessRowValues() : base(StringComparer.OrdinalIgnoreCase) { }
    }

    /// <summary>A typed table in a document model.</summary>
    public sealed partial class AccessTable : AccessNamedObject {
        internal readonly List<Dictionary<string, object?>> Rows = new List<Dictionary<string, object?>>();
        internal int? NativeDefinitionPage;
        internal AccessTable(AccessDocument document, string name) : base(document, name) {
            Columns = new AccessColumnCollection(this); Indexes = new AccessIndexCollection(this);
        }
        /// <summary>Sets one qualified ACE 14 table event definition without invoking it or changing sibling events.</summary>
        public void SetDataMacro(AccessDataMacroEvent tableEvent, params AccessDataMacroStatement[] statements) =>
            Document.SetDataMacro(this, tableEvent, statements);

        /// <summary>Removes one qualified ACE 14 table event without invoking it. Other events retain their order and XML.</summary>
        /// <exception cref="KeyNotFoundException">The table has no definition for this event.</exception>
        public void RemoveDataMacro(AccessDataMacroEvent tableEvent) => Document.RemoveDataMacro(this, tableEvent);

        /// <summary>Renames this table when no stored dependency must be rewritten.</summary>
        public void Rename(string name) => Document.ChangeTable(this, ValidateName(name));

        /// <summary>Field definitions in ordinal order.</summary>
        public AccessColumnCollection Columns { get; }
        /// <summary>Typed index definitions.</summary>
        public AccessIndexCollection Indexes { get; }
        /// <summary>Number of modeled rows, without reading any native table.</summary>
        public long RowCount { get { EnsureAttached(); if (IsLinked) throw new NotSupportedException("Linked-table row counts require a separately authorized provider; targets are never resolved by the document codec."); return Document.ResolveNativeReadTable(this)?.RowCount ?? Rows.Count; } }
        /// <summary>Whether this is a system or hidden table kept outside the user-table collection.</summary>
        public bool IsSystem { get; internal set; }
        /// <summary>Whether this definition refers to an external table whose target is never opened.</summary>
        public bool IsLinked => LinkedTable != null;
        /// <summary>Inert, credential-redacted linked-table metadata, or null for a local table.</summary>
        public AccessLinkedTableInfo? LinkedTable { get; internal set; }
        /// <summary>Persisted table properties; unknown property values retain their raw representation.</summary>
        public IReadOnlyDictionary<string, object?> Properties { get; internal set; } = new System.Collections.ObjectModel.ReadOnlyDictionary<string, object?>(new Dictionary<string, object?>());
        /// <summary>Exact persisted property-map bytes, including uninterpreted chunks. Null for a new model or an absent map.</summary>
        public AccessOpaqueValue? NativeProperties { get; internal set; }
        /// <summary>Appends validated values to the model, retaining omitted fields separately from explicit nulls.</summary>
        public void AppendRow(AccessRowValues values) {
            EnsureAttached(); Document.EnsureMutable(this);
            ArgumentNullException.ThrowIfNull(values);
            Dictionary<string, object?> row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, object?> pair in values) {
                AccessColumn column = Columns[pair.Key];
                column.ValidateValue(pair.Value);
                row.Add(column.Name, CopyValue(pair.Value));
            }
            Rows.Add(row); Document.Changed(() => Rows.RemoveAt(Rows.Count - 1), Id, "row.append");
        }
        internal static object? CopyValue(object? value) => value is byte[] bytes ? (byte[])bytes.Clone() : value;
        /// <summary>Applies keyed changes to a loaded local table. Save the document explicitly to persist them.</summary>
        /// <remarks>Use BeginUpdate to group related tables. Within a scope, each key can occur once per table.
        /// The complete set is checked at commit, so parents and children may be edited in either order.</remarks>
        public void EditRows(IEnumerable<AccessRowEdit> edits, CancellationToken cancellationToken = default) {
            EnsureAttached();
            Document.EditRows(this, edits, cancellationToken);
        }
        /// <summary>Reads rows in storage order as name/value pairs, for example for a form preview or a report. Null values are null, not DBNull.</summary>
        /// <remarks>Rows are read while you enumerate them. Finish or stop enumerating before changing the document.</remarks>
        public IEnumerable<IReadOnlyDictionary<string, object?>> ReadRows(CancellationToken cancellationToken = default) {
            EnsureAttached();
            return Read();

            IEnumerable<IReadOnlyDictionary<string, object?>> Read() {
                using var reader = OpenDataReader(cancellationToken);
                while (reader.Read()) {
                    var row = new AccessRowValues();
                    for (int i = 0; i < reader.FieldCount; i++) row.Add(reader.GetName(i), reader.IsDBNull(i) ? null : reader.GetValue(i));
                    yield return row;
                }
            }
        }

        /// <summary>Opens a forward-only reader over modeled rows. Its lease blocks edits until disposal.</summary>
        public AccessDataReader OpenDataReader(CancellationToken cancellationToken = default) {
            EnsureAttached(); cancellationToken.ThrowIfCancellationRequested();
            if (IsLinked) throw new NotSupportedException("Linked tables are inert metadata; no target connection is opened.");
            return new AccessDataReader(this, cancellationToken);
        }
    }

    /// <summary>Field definitions for one table.</summary>
    public sealed class AccessColumnCollection : AccessObjectCollection<AccessColumn> {
        private readonly AccessTable _table;
        internal AccessColumnCollection(AccessTable table) : base(table.Document) { _table = table; }
        /// <summary>Removes the field and its values if no retained object depends on it.</summary>
        public void Remove(string name) => Document.ChangeColumn(this[name], null, null);

        /// <summary>Adds a sequential AutoNumber field whose first omitted value is seed. The model retains omission; native creation allocates values.</summary>
        public AccessColumn AddAutoNumber(string name, int seed = 1) {
            ArgumentOutOfRangeException.ThrowIfLessThan(seed, 1);
            AccessColumn column = Add(name, AccessDataType.AutoNumber); column.AutoNumberSeed = seed; return column;
        }
        /// <summary>Adds a Decimal field with explicit precision and scale. Native saving rejects values requiring rounding.</summary>
        public AccessColumn AddDecimal(string name, int precision = 28, int scale = 0) {
            if (precision < 1 || precision > 28) throw new ArgumentOutOfRangeException(nameof(precision));
            ArgumentOutOfRangeException.ThrowIfNegative(scale);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(scale, precision);
            AccessColumn column = Add(name, AccessDataType.Decimal); column.Precision = precision; column.Scale = scale; return column;
        }
        /// <summary>Adds a column. Existing records receive null, or false for Yes/No. ShortText defaults to 255 characters.</summary>
        public AccessColumn Add(string name, AccessDataType type, int? maxLength = null) {
            _table.EnsureAttached();
            if (Items.Count == 255) throw new InvalidOperationException("An Access table cannot declare more than 255 columns.");
            if (Document.Queries.Any(q => q.Model?.Shadows(_table, name) == true))
                throw new ArgumentException("This field would shadow a query parameter or output alias.", nameof(name));
            AccessColumn column = new AccessColumn(_table, name, type, maxLength);
            column.HasGeneralLegacySort = type == AccessDataType.ShortText; // New fields are written with this collation.
            if (_table.NativeDefinitionPage != null) Document.AddNativeColumn(column);
            else {
                AddItem(column, _table);
                if (type == AccessDataType.Boolean && _table.Rows.Count != 0) {
                    foreach (var row in _table.Rows) row.Add(name, false);
                    Document.Changed(() => { foreach (var row in _table.Rows) row.Remove(name); }, column.Id);
                }
            }
            return column;
        }
    }

    /// <summary>A typed column with its field rules and native metadata.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class AccessColumn : AccessNamedObject {
        // The declared native text type remains available while reader metadata describes the opaque returned value.
        internal bool HasGeneralLegacySort { get; set; }
        internal bool HasOpaqueTextValues { get; set; }
        internal AccessColumn(AccessTable table, string name, AccessDataType type, int? maxLength) : base(table.Document, name) {
            if (!Enum.IsDefined(typeof(AccessDataType), type)) throw new ArgumentOutOfRangeException(nameof(type));
            if (type == AccessDataType.ShortText) { maxLength ??= 255; if (maxLength < 1 || maxLength > 255) throw new ArgumentOutOfRangeException(nameof(maxLength)); }
            else if (maxLength != null) throw new ArgumentException("maxLength is declared only for ShortText.", nameof(maxLength));
            Table = table; DataType = type; MaxLength = maxLength; IsAutoNumber = type == AccessDataType.AutoNumber; AutoNumberSeed = IsAutoNumber ? 1 : (int?)null;
        }
        /// <summary>Owning table.</summary>
        public AccessTable Table { get; }
        /// <summary>Declared field type.</summary>
        public AccessDataType DataType { get; internal set; }
        /// <summary>Renames this field when the document can account for its references.</summary>
        public void Rename(string name) => Document.ChangeColumn(this, ValidateName(name), null);

        /// <summary>Widens an integer or Single, or resizes Short Text when all stored values fit.</summary>
        public void ChangeType(AccessDataType type, int? maxLength = null) =>
            Document.ChangeColumn(this, Name, new AccessColumn(Table, Name, type, maxLength));
        /// <summary>Maximum text length, or null for other types.</summary>
        public int? MaxLength { get; internal set; }
        /// <summary>Whether the native field allocates an engine-generated integer or GUID. Reading does not allocate new values.</summary>
        public bool IsAutoNumber { get; internal set; }
        /// <summary>Initial sequential seed for an authored AutoNumber field. Null for loaded native fields whose initial seed has not been decoded.</summary>
        public int? AutoNumberSeed { get; internal set; }
        /// <summary>Whether this native text field stores hyperlink syntax. Its stored text is retained unchanged.</summary>
        public bool IsHyperlink { get; internal set; }
        /// <summary>Whether this native memo field has rich-text formatting. Reading does not render or strip markup.</summary>
        public bool IsRichText { get; internal set; }
        /// <summary>Whether the native field is calculated. Loading never evaluates its expression.</summary>
        public bool IsCalculated { get; internal set; }
        /// <summary>Native structured-field definition, or null for a scalar/model field.</summary>
        public AccessComplexDefinition? ComplexDefinition { get; internal set; }
        /// <summary>Native numeric precision, or null when no precision is declared.</summary>
        public int? Precision { get; internal set; }
        /// <summary>Native numeric scale, or null when no scale is declared.</summary>
        public int? Scale { get; internal set; }
        /// <summary>Persisted field properties, including required/default/validation and lookup metadata. Expressions remain inert.</summary>
        public IReadOnlyDictionary<string, object?> Properties { get; internal set; } = new System.Collections.ObjectModel.ReadOnlyDictionary<string, object?>(new Dictionary<string, object?>());
        /// <summary>Whether the field requires a non-null value. Key and AutoNumber constraints apply separately.</summary>
        public bool IsRequired {
            get => Properties.TryGetValue("Required", out var value) && value is true;
            set => Document.SetFieldRule(this, "Required", value);
        }

        /// <summary>Whether text may be empty. Text fields in new table models allow empty values by default. Added native fields inherit the engine default of false.</summary>
        public bool AllowZeroLength {
            get => DataType is AccessDataType.ShortText or AccessDataType.LongText &&
                (Properties.TryGetValue("AllowZeroLength", out var value) ? value is true : Table.NativeDefinitionPage == null);
            set {
                if (DataType is not (AccessDataType.ShortText or AccessDataType.LongText))
                    throw new InvalidOperationException("Only a text field can permit empty strings.");
                Document.SetFieldRule(this, "AllowZeroLength", value);
            }
        }

        internal void ValidateValue(object? value) {
            if (value == null) return;
            bool valid = DataType switch {
                AccessDataType.AutoNumber or AccessDataType.Int32 => value is int,
                AccessDataType.ShortText => value is string text && text.Length <= MaxLength,
                AccessDataType.LongText => value is string,
                AccessDataType.Currency => value is decimal amount && AccessCurrency.IsValid(amount),
                AccessDataType.Double => value is double number && !double.IsNaN(number) && !double.IsInfinity(number),
                AccessDataType.DateTime or AccessDataType.ExtendedDateTime => value is DateTime,
                AccessDataType.Boolean => value is bool,
                AccessDataType.Guid => value is Guid,
                AccessDataType.Binary => value is byte[], AccessDataType.Byte => value is byte,
                AccessDataType.Int16 => value is short, AccessDataType.Int64 => value is long,
                AccessDataType.Single => value is float single && !float.IsNaN(single) && !float.IsInfinity(single),
                AccessDataType.Decimal => value is decimal, _ => false
            };
            if (!valid) throw new ArgumentException($"Value for '{Name}' does not satisfy {DataType}.");
        }
    }
}
