namespace OfficeIMO.OpenDocument;

/// <summary>The physical form an OpenDocument save writes.</summary>
public enum OdfFileFormat {
    /// <summary>A ZIP package (.odt, .ods, .odp, .odg and their templates).</summary>
    Package,
    /// <summary>A single flat XML document (.fodt, .fods, .fodp, .fodg) with images inlined.</summary>
    FlatXml
}
