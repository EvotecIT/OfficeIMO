namespace OfficeIMO;

/// <summary>How text is displayed in capitals without changing the stored characters.</summary>
/// <remarks>
/// This is a display property, as Word's caps and PowerPoint's capitalization are. To change the stored text itself, use
/// <see cref="OfficeIMO.Drawing.OfficeTextCase"/>.
/// </remarks>
public enum OfficeCapitalization {
    /// <summary>Text is displayed as stored.</summary>
    None,
    /// <summary>Every letter is displayed as a capital.</summary>
    AllCaps,
    /// <summary>Lowercase letters are displayed as smaller capitals.</summary>
    SmallCaps
}
