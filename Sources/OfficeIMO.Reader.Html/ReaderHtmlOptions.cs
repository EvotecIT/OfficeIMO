using OfficeIMO.Html;
using OfficeIMO.Markdown.Html;
using System.Text;

namespace OfficeIMO.Reader.Html;

/// <summary>
/// Options for HTML ingestion pipeline (HTML -> Markdown).
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderHtmlOptions {
    /// <summary>Starts a new chunk at Markdown headings when possible.</summary>
    public bool ChunkByHeadings { get; set; } = true;

    /// <summary>
    /// Explicit byte encoding for stream and file input. When null, the reader detects a BOM or HTML meta charset and otherwise uses UTF-8.
    /// </summary>
    public Encoding? Encoding { get; set; }

    /// <summary>
    /// Creates the default OfficeIMO HTML reader profile.
    /// </summary>
    /// <returns>A new <see cref="ReaderHtmlOptions"/> instance using the default HTML-to-Markdown profile.</returns>
    public static ReaderHtmlOptions CreateOfficeIMOProfile() => new ReaderHtmlOptions {
        HtmlToMarkdownOptions = HtmlMarkdownExportOptions.CreateOfficeIMOProfile()
    };

    /// <summary>
    /// Creates a portable HTML reader profile that favors portable Markdown output.
    /// </summary>
    /// <returns>A new <see cref="ReaderHtmlOptions"/> instance using the portable HTML-to-Markdown profile.</returns>
    public static ReaderHtmlOptions CreatePortableProfile() => new ReaderHtmlOptions {
        HtmlToMarkdownOptions = HtmlMarkdownExportOptions.CreatePortableProfile()
    };

    /// <summary>
    /// Creates a bounded HTML reader profile for untrusted or size-sensitive HTML ingestion.
    /// </summary>
    /// <param name="maxInputCharacters">Maximum HTML input length accepted by the HTML-to-Markdown stage.</param>
    /// <returns>A new <see cref="ReaderHtmlOptions"/> instance with a configured HTML input character limit.</returns>
    public static ReaderHtmlOptions CreateUntrustedHtmlProfile(int maxInputCharacters) {
        if (maxInputCharacters <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maxInputCharacters), "Maximum input characters must be greater than zero.");
        }

        var options = HtmlMarkdownExportOptions.CreatePortableProfile();
        options.MaxInputCharacters = maxInputCharacters;
        HtmlLoadOptions conversionOptions = HtmlLoadOptions.UntrustedDefaults;
        conversionOptions.Limits.MaxInputCharacters = maxInputCharacters;

        return new ReaderHtmlOptions {
            ConversionOptions = conversionOptions,
            HtmlToMarkdownOptions = options
        };
    }

    /// <summary>
    /// Shared parsing, trust, URL-policy, and complexity options applied before the reader projects HTML.
    /// </summary>
    public HtmlLoadOptions? ConversionOptions { get; set; }

    /// <summary>
    /// Options passed to HTML-to-Markdown conversion stage.
    /// </summary>
    public HtmlMarkdownExportOptions? HtmlToMarkdownOptions { get; set; }

    /// <summary>
    /// Creates a copy of the current options instance so reader registrations can reuse templates safely.
    /// </summary>
    /// <returns>A new <see cref="ReaderHtmlOptions"/> with cloned nested HTML-to-Markdown options.</returns>
    public ReaderHtmlOptions Clone() => new ReaderHtmlOptions {
        ConversionOptions = ConversionOptions?.Clone(),
        HtmlToMarkdownOptions = HtmlToMarkdownOptions?.Clone(),
        ChunkByHeadings = ChunkByHeadings,
        Encoding = Encoding is { IsReadOnly: false } ? (System.Text.Encoding)Encoding.Clone() : Encoding
    };
}
