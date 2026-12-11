namespace OfficeIMO;

/// <summary>Controls what an export, conversion, render or save does when its output cannot carry all of the source.</summary>
public enum OfficeLossPolicy {
    /// <summary>Write the output and report what was dropped or approximated in the result's diagnostics.</summary>
    Report = 0,

    /// <summary>Throw instead of writing output that drops or approximates source content.</summary>
    Fail = 1
}
