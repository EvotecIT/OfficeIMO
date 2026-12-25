namespace OfficeIMO.Html;

/// <summary>Controls whether shadow roots written as HTML templates are rendered.</summary>
public enum HtmlSerializedShadowRoots {
    /// <summary>
    /// Renders declarative shadow roots (<c>template shadowrootmode</c>) for every source, and Chromium's MHTML
    /// snapshots (<c>template shadowmode</c>) only for MHTML sources.
    /// </summary>
    Auto = 0,

    /// <summary>Renders both kinds for every source.</summary>
    Enabled = 1,

    /// <summary>Leaves the templates inert for every source.</summary>
    Disabled = 2
}
