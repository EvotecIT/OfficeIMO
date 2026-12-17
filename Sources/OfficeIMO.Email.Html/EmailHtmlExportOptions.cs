namespace OfficeIMO.Email;

/// <summary>Settings for writing one email message as a safe local HTML copy.</summary>
/// <remarks>
/// Email to HTML formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> must stay null. <see cref="OfficeOutputOptions.FileConflict"/> supports
/// <see cref="OfficeFileConflictPolicy.Replace"/> and <see cref="OfficeFileConflictPolicy.Fail"/>.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailHtmlExportOptions : OfficeOutputOptions {
    /// <summary>
    /// Writes every attachment into the resource folder next to the HTML file and links it below the message. Embedded body
    /// images are always written. Only a save to a path can write attachments.
    /// </summary>
    public bool IncludeAttachments { get; set; }

    /// <summary>Creates an independent copy of these settings.</summary>
    public EmailHtmlExportOptions Clone() => (EmailHtmlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailHtmlExportOptions { IncludeAttachments = IncludeAttachments };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Email to HTML");
        if (Progress != null) throw new ArgumentException("Email to HTML reports no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy one conversion works on.</summary>
    internal static EmailHtmlExportOptions CreateEffective(EmailHtmlExportOptions? options) {
        EmailHtmlExportOptions effective = (options ?? new EmailHtmlExportOptions()).Clone();
        effective.Validate();
        return effective;
    }
}
