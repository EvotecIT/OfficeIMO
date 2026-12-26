namespace OfficeIMO.BrowserData;

/// <summary>A bookmark file format.</summary>
public enum BrowserBookmarkFormat {
    /// <summary>Netscape bookmark HTML, which every browser imports and exports.</summary>
    NetscapeHtml,
    /// <summary>The <c>Bookmarks</c> file of Chromium browsers.</summary>
    ChromiumJson,
    /// <summary>A Firefox bookmark backup as plain JSON.</summary>
    FirefoxJson,
    /// <summary>A Firefox bookmark backup compressed as <c>jsonlz4</c>.</summary>
    FirefoxJsonLz4,
    /// <summary>Safari's <c>Bookmarks.plist</c>, binary or XML. Read only.</summary>
    SafariPropertyList,
    /// <summary>A CSV table with one row per bookmark. Write only.</summary>
    Csv,
    /// <summary>A nested Markdown list. Write only.</summary>
    Markdown,
    /// <summary>An OPML outline. Write only.</summary>
    Opml
}
