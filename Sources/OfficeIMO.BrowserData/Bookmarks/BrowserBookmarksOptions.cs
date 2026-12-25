namespace OfficeIMO.BrowserData;

/// <summary>Starting content for <see cref="BrowserBookmarks.Create(BrowserBookmarksCreateOptions?)"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class BrowserBookmarksCreateOptions {
    /// <summary>Name of the toolbar folder in formats that show one. Defaults to "Bookmarks bar".</summary>
    public string ToolbarTitle { get; set; } = BrowserBookmarks.ToolbarName;
}

/// <summary>Format and limits for reading bookmarks.</summary>
[PowerForge.Fluent.Fluent]
public sealed class BrowserBookmarksLoadOptions {
    /// <summary>The file's format, or null to detect it from the content.</summary>
    public BrowserBookmarkFormat? Format { get; set; }
    /// <summary>
    /// Encoding of a bookmark HTML file. Null, the default, reads UTF-8 where the bytes are valid UTF-8, and otherwise the encoding
    /// the file names, or Windows-1252. The other formats have an encoding of their own and ignore this.
    /// </summary>
    public Encoding? Encoding { get; set; }
    /// <summary>Receives the report once when a load completes, including when there is nothing to report.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }
    /// <summary>
    /// Maximum size of the file, and of the JSON inside a compressed Firefox backup. Defaults to 64 MiB. Firefox's own database,
    /// which also holds its history, can have 16 times as much.
    /// </summary>
    public long MaxInputBytes { get; set; } = 64L * 1024L * 1024L;
    /// <summary>Maximum folder depth. Defaults to 90, about what Chromium browsers can read, and cannot exceed 200.</summary>
    public int MaxDepth { get; set; } = 90;
    /// <summary>Maximum number of bookmarks, folders and separators. Defaults to 500,000.</summary>
    public int MaxNodes { get; set; } = 500_000;

    internal BrowserBookmarksLoadOptions Snapshot() {
        var copy = (BrowserBookmarksLoadOptions)MemberwiseClone();
        if (copy.Format is { } format && !OfficeRuntimeCompatibility.IsDefined(format)) throw new ArgumentOutOfRangeException(nameof(Format));
        ArgumentOutOfRangeException.ThrowIfLessThan(copy.MaxInputBytes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(copy.MaxDepth, 1);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(copy.MaxDepth, BrowserBookmarkFolder.DeepestLevel);
        ArgumentOutOfRangeException.ThrowIfLessThan(copy.MaxNodes, 1);
        return copy;
    }
}

/// <summary>Format and shared output settings for saving bookmarks.</summary>
/// <remarks>Dates are written in UTC and no other value depends on a culture, so <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class BrowserBookmarksSaveOptions : OfficeOutputOptions {
    /// <summary>The format to write. Null takes it from the file extension, then from the loaded file, then Netscape HTML.</summary>
    public BrowserBookmarkFormat? Format { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public BrowserBookmarksSaveOptions Clone() => (BrowserBookmarksSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new BrowserBookmarksSaveOptions { Format = Format };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Bookmark");
        if (Progress != null) throw new ArgumentException("Bookmark saves report no progress, so Progress must stay null.", nameof(Progress));
        if (Format is { } format && !OfficeRuntimeCompatibility.IsDefined(format)) throw new ArgumentOutOfRangeException(nameof(Format));
        if (Format == BrowserBookmarkFormat.SafariPropertyList)
            throw new NotSupportedException("Safari property lists can't be written. Save Netscape HTML and import it in Safari.");
    }

    internal static BrowserBookmarksSaveOptions Snapshot(BrowserBookmarksSaveOptions? options) {
        BrowserBookmarksSaveOptions copy = options?.Clone() ?? new BrowserBookmarksSaveOptions();
        copy.Validate();
        return copy;
    }
}
