namespace OfficeIMO.BrowserData;

/// <summary>The browser a profile belongs to.</summary>
public enum BrowserKind {
    /// <summary>Another browser built on Chromium, or one the folder doesn't name.</summary>
    Chromium,
    /// <summary>Google Chrome.</summary>
    Chrome,
    /// <summary>Microsoft Edge.</summary>
    Edge,
    /// <summary>Brave.</summary>
    Brave,
    /// <summary>Mozilla Firefox.</summary>
    Firefox,
    /// <summary>Apple Safari.</summary>
    Safari,
    /// <summary>Opera, without Opera GX and other editions.</summary>
    Opera,
    /// <summary>Vivaldi.</summary>
    Vivaldi
}
