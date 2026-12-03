namespace OfficeIMO.Epub;

/// <summary>Reader-specific behavior layered over the EPUB package writer.</summary>
public enum EpubReaderProfile {
    /// <summary>Standard EPUB serialization.</summary>
    Standard,
    /// <summary>Reflowable Kobo Enhanced EPUB with stable reading locations.</summary>
    Kobo,
    /// <summary>Standard EPUB with offline Send to Kindle findings in the write report.</summary>
    SendToKindle,
    /// <summary>E-ink layout with a 1080 × 1440 raster image box.</summary>
    EInkCompact,
    /// <summary>E-ink layout with a 1440 × 1920 raster image box.</summary>
    EInkLarge
}
