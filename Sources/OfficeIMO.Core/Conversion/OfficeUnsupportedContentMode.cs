namespace OfficeIMO;

/// <summary>What a text or document conversion writes for source content the target format cannot express.</summary>
/// <remarks>Either choice is reported as loss, so <see cref="OfficeLossPolicy.Fail"/> rejects both.</remarks>
public enum OfficeUnsupportedContentMode {
    /// <summary>Keep a readable stand-in: the original source text, or a comment or placeholder that names the content.</summary>
    Keep = 0,

    /// <summary>Leave the content out of the output.</summary>
    Omit = 1
}
