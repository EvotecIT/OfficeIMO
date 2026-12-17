using OfficeIMO.Email;
using OfficeIMO.Html;

namespace OfficeIMO.Mhtml;

/// <summary>Settings for loading an MHTML archive: the bounded MIME reader and the HTML parse of the root document.</summary>
[PowerForge.Fluent.Fluent]
public sealed class MhtmlLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    private EmailLoadOptions _mimeOptions = new EmailLoadOptions();
    private HtmlLoadOptions _htmlOptions = new HtmlLoadOptions();

    /// <summary>Limits of the MIME reader that unpacks the archive. Defaults to the bounded <see cref="EmailLoadOptions"/> defaults.</summary>
    public EmailLoadOptions MimeOptions {
        get => _mimeOptions;
        set => _mimeOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Parser, trust and URL settings for the root HTML document. The archive base URI and embedded resources are applied on top.</summary>
    public HtmlLoadOptions HtmlOptions {
        get => _htmlOptions;
        set => _htmlOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy, including the HTML settings.</summary>
    public MhtmlLoadOptions Clone() => new MhtmlLoadOptions { OnReport = OnReport, MimeOptions = MimeOptions.Clone(), HtmlOptions = HtmlOptions.Clone() };
}
