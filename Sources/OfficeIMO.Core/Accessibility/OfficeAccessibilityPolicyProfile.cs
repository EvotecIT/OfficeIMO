namespace OfficeIMO;

/// <summary>Built-in accessibility policy profiles shared by the Word, PowerPoint and Excel checkers.</summary>
public enum OfficeAccessibilityPolicyProfile {
    /// <summary>Practical policy suitable for ordinary CI gates. Structural risks are warnings.</summary>
    Default,
    /// <summary>Stricter policy: structural risks are errors and explicit metadata is required. Heuristic findings stay warnings.</summary>
    Strict
}
