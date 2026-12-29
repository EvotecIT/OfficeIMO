namespace OfficeIMO.Excel {
    /// <summary>
    /// An error newer than the codes a cell can store, such as #SPILL! or #CALC!. The cell stores an older error, which Excel
    /// versions without the newer one show, and its value metadata names a rich value with these fields.
    /// </summary>
    internal sealed class RichValueError {
        internal RichValueError(IReadOnlyList<(string Name, string Type, string Value)> fields) {
            Fields = fields;
            Key = string.Join("\u0001", fields.Select(static field => field.Name + "\u0002" + field.Type + "\u0002" + field.Value));
            Text = fields.FirstOrDefault(static field => field.Name == "errorType").Value switch { "8" => "#SPILL!", "13" => "#CALC!", _ => null };
        }

        /// <summary>What the cell shows, or null for an error that is not known here and shows the stored one.</summary>
        internal string? Text { get; }

        internal IReadOnlyList<(string Name, string Type, string Value)> Fields { get; }

        /// <summary>Equal for errors with the same fields.</summary>
        internal string Key { get; }

        /// <summary>Whether the fields hold all there is, so another workbook can hold the same error.</summary>
        internal bool IsSelfContained => Fields.All(static item => IsPlainType(item.Type));

        /// <summary>Whether a field holds its value itself. Other types name further rich values, arrays or property bags.</summary>
        internal static bool IsPlainType(string? type) => type is "i" or "b" or "d" or "s" or "e";
    }
}
