namespace OfficeIMO;

/// <summary>Which pages a header or footer appears on.</summary>
public enum OfficeHeaderFooterKind {
    /// <summary>Every page without a first-page or even-page variant; the odd pages when even pages have their own.</summary>
    Default,
    /// <summary>The first page of a section.</summary>
    First,
    /// <summary>Even pages.</summary>
    Even
}
