namespace OfficeIMO.Pdf;

/// <summary>Controls which occurrences of a flow group are shown when layout reaches the group more than once, such as in a header or in repeated content.</summary>
public enum PdfFlowOccurrence {
    /// <summary>Shows the group every time layout reaches it.</summary>
    Default,
    /// <summary>Shows the group only the first time, for example only on the first page that uses a header.</summary>
    ShowOnce,
    /// <summary>Leaves out the first occurrence and shows every later one. Body content that is not repeated has a single occurrence, so it stays hidden.</summary>
    SkipOnce,
    /// <summary>
    /// Shows the group again at the top of every page or column on which its enclosing element, panel or row column continues.
    /// The first copy is tagged content; the later copies are pagination artifacts, so assistive technology reads the group once.
    /// </summary>
    Repeat
}
