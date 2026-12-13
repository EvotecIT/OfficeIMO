namespace OfficeIMO.Project;

/// <summary>Known native presentation storage families. The underlying records remain inert.</summary>
public enum ProjectPresentationKind {
    /// <summary>View definitions.</summary>
    View,
    /// <summary>Table layouts.</summary>
    Table,
    /// <summary>Filter definitions.</summary>
    Filter,
    /// <summary>Grouping definitions.</summary>
    Group,
    /// <summary>Drawing storage.</summary>
    Drawing,
    /// <summary>Report definitions.</summary>
    Report
}
