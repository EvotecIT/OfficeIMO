namespace OfficeIMO.OpenDocument;

/// <summary>Settings of a data pilot field beyond its source, orientation and function.</summary>
internal sealed class OdsDataPilotFieldSettings {
    /// <summary>The item that a page field shows; null shows every item.</summary>
    internal string? SelectedPage { get; set; }

    /// <summary>Whether the field places the data fields on an axis instead of reading a source column.</summary>
    internal bool IsDataLayout { get; set; }

    internal IReadOnlyList<string> HiddenMembers { get; set; } = Array.Empty<string>();
    internal OdsDataPilotFieldReference? Reference { get; set; }
    internal OdsDataPilotFieldGroups? Groups { get; set; }
}

/// <summary>How a data field shows its values, for example as a share of the total.</summary>
internal sealed class OdsDataPilotFieldReference {
    internal OdsDataPilotFieldReference(string type, string fieldName, string memberType, string? memberName = null) {
        Type = type;
        FieldName = fieldName;
        MemberType = memberType;
        MemberName = memberName;
    }

    internal string Type { get; }
    internal string FieldName { get; }
    internal string MemberType { get; }
    internal string? MemberName { get; }
}

/// <summary>A condition that the records of the source range meet; blank cells have neither text nor number.</summary>
internal sealed class OdsDataPilotCondition {
    internal OdsDataPilotCondition(int column, string? text, double? number, bool isEqual) {
        Column = column;
        Text = text;
        Number = number;
        IsEqual = isEqual;
    }

    /// <summary>The position of the column in the source range, from zero.</summary>
    internal int Column { get; }
    internal string? Text { get; }

    /// <summary>The value of a number, date, time or boolean, which readers compare without regard to its format and language.</summary>
    internal double? Number { get; }
    internal bool IsEqual { get; }
}

/// <summary>Groups of the values of a source field: number or date ranges, or named lists of members.</summary>
internal sealed class OdsDataPilotFieldGroups {
    internal OdsDataPilotFieldGroups(string sourceFieldName) => SourceFieldName = sourceFieldName;

    internal string SourceFieldName { get; }

    /// <summary>The date part to group by; null groups numbers, or the named members only.</summary>
    internal string? GroupedBy { get; set; }

    /// <summary>First value of the range as a number or date; null when it follows the data.</summary>
    internal string? Start { get; set; }
    internal string? End { get; set; }
    internal bool HasBounds { get; set; }
    internal double? Step { get; set; }
    internal IReadOnlyList<KeyValuePair<string, IReadOnlyList<string>>> Members { get; set; } =
        Array.Empty<KeyValuePair<string, IReadOnlyList<string>>>();
}
