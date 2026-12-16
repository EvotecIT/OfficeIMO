namespace OfficeIMO.Drawing;

/// <summary>What happens when an added font face matches a face already registered in an <see cref="OfficeFontFaceCollection"/>.</summary>
public enum OfficeFontCollisionPolicy {
    /// <summary>The added face replaces the registered face.</summary>
    Replace,

    /// <summary>The registered face is kept and the added face is skipped.</summary>
    Keep
}
