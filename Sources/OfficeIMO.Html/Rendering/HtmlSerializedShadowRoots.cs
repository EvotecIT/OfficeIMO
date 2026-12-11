namespace OfficeIMO.Html;

/// <summary>Controls whether serialized shadow roots (Chromium MHTML <c>template shadowmode</c> snapshots) are rendered.</summary>
public enum HtmlSerializedShadowRoots {
    /// <summary>Projects them for MHTML sources and leaves ordinary HTML unchanged.</summary>
    Auto = 0,

    /// <summary>Projects them into static render content for every source.</summary>
    Enabled = 1,

    /// <summary>Leaves the templates inert for every source.</summary>
    Disabled = 2
}
