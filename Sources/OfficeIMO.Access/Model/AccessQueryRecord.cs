namespace OfficeIMO.Access {
    /// <summary>One inert native saved-query record, including uninterpreted attributes and exact row bytes.</summary>
    public sealed class AccessQueryRecord {
        internal AccessQueryRecord(byte attribute, string? name1, string? name2, string? expression, short? flag, int? extra, byte[]? order, byte[] nativeBytes) {
            Attribute = attribute; Name1 = name1; Name2 = name2; Expression = expression; Flag = flag; Extra = extra; _order = order;
            NativeBytes = new AccessOpaqueValue(attribute, nativeBytes, "Exact MSysQueries row; reading never executes SQL.");
        }
        private readonly byte[]? _order;
        /// <summary>Persisted query-record attribute.</summary>
        public byte Attribute { get; }
        /// <summary>First persisted name/argument.</summary>
        public string? Name1 { get; }
        /// <summary>Second persisted name/argument.</summary>
        public string? Name2 { get; }
        /// <summary>Persisted SQL fragment, evaluated by no document-library operation.</summary>
        public string? Expression { get; }
        /// <summary>Optional persisted flag/type.</summary>
        public short? Flag { get; }
        /// <summary>Optional persisted extra argument.</summary>
        public int? Extra { get; }
        /// <summary>Exact record representation.</summary>
        public AccessOpaqueValue NativeBytes { get; }
        /// <summary>Returns a defensive copy of the native ordering key.</summary>
        public byte[]? GetOrderBytes() => _order == null ? null : (byte[])_order.Clone();
    }

    /// <summary>Inert declared query parameter. Unknown type codes remain available without coercion.</summary>
    public sealed class AccessQueryParameter {
        internal AccessQueryParameter(string name, int nativeType, AccessDataType type) { Name = name; NativeType = nativeType; DataType = type; }
        internal static bool IsDelimited(string name) =>
            name.Length > 2 && name[0] == '[' && name[name.Length - 1] == ']' &&
            name.IndexOf('[', 1) < 0 && name.IndexOf(']') == name.Length - 1;

        internal static string Unwrap(string name) => IsDelimited(name) ? name.Substring(1, name.Length - 2) : name;
        internal string IdentifierName => Unwrap(Name);

        internal static AccessQueryParameter ForField(AccessColumn field, string parameterName) {
            field.EnsureAttached();
            AccessNamedObject.ValidateName(parameterName);
            if (parameterName.Any(c => !char.IsLetterOrDigit(c) && c != '_') || !char.IsLetter(parameterName[0]) ||
                field.Table.Columns.Any(c => StringComparer.OrdinalIgnoreCase.Equals(c.Name, parameterName)))
                throw new ArgumentException("Use a unique parameter identifier distinct from field names.", nameof(parameterName));
            var type = field.DataType == AccessDataType.AutoNumber ? AccessDataType.Int32 : field.DataType;
            int code = type switch {
                AccessDataType.Boolean => 1, AccessDataType.Byte => 2,
                AccessDataType.Int16 => 3, AccessDataType.Int32 => 4,
                AccessDataType.Currency => 5, AccessDataType.Single => 6,
                AccessDataType.Double => 7, AccessDataType.DateTime => 8,
                AccessDataType.ShortText => 10, AccessDataType.Guid => 15,
                _ => throw new NotSupportedException("Unsupported query parameter type.")
            };
            return new AccessQueryParameter(parameterName, code, type);
        }

        internal void Validate(AccessColumn field) {
            if (ForField(field, Name).DataType != DataType)
                throw new InvalidOperationException("The parameter no longer matches the field type.");
        }

        internal static string Declare(IEnumerable<AccessQueryParameter> parameters) {
            string declarations = string.Join(", ", parameters.Select(p =>
                $"[{p.Name}] {AccessNativeDatabase.ParameterType(p.NativeType)}"));
            return declarations.Length == 0 ? "" : $"PARAMETERS {declarations};\n";
        }

        /// <summary>Parameter name.</summary>
        public string Name { get; }
        /// <summary>Native declared type code.</summary>
        public int NativeType { get; }
        /// <summary>Common type, or Unknown for an unqualified declaration.</summary>
        public AccessDataType DataType { get; }
    }
}
