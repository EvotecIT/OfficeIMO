namespace OfficeIMO.Email;

/// <summary>
/// Reads links and hidden text from an HTML body for <see cref="EmailExplainer"/>, without a dependency of this package on
/// an HTML engine. OfficeIMO.Email.Html provides an implementation.
/// </summary>
public interface IEmailHtmlInspector {
    /// <summary>
    /// Inspects an HTML body without network access. Implementations bound their work and report content they could not
    /// inspect through <see cref="EmailHtmlInspection.LinksIncompleteReason"/> and
    /// <see cref="EmailHtmlInspection.HiddenTextIncompleteReason"/>.
    /// </summary>
    /// <param name="html">HTML body, already limited to <see cref="EmailExplanationOptions.MaxBodyCharacters"/>.</param>
    /// <param name="maxLinks">Number of links after which to stop. The caller reports that there are more.</param>
    /// <param name="cancellationToken">Cancels the inspection.</param>
    EmailHtmlInspection Inspect(string html, int maxLinks, CancellationToken cancellationToken);
}

/// <summary>Links and hidden text found in an HTML body.</summary>
public sealed class EmailHtmlInspection {
    /// <summary>Creates an inspection result.</summary>
    /// <param name="links">Links in document order.</param>
    /// <param name="hiddenText">Text a reader does not see.</param>
    /// <param name="linksIncompleteReason">Which links or link texts were not read and why, or null when all were.</param>
    /// <param name="hiddenTextIncompleteReason">What was not searched for hidden text and why, or null when all was.</param>
    public EmailHtmlInspection(IReadOnlyList<EmailHtmlLink> links, IReadOnlyList<EmailHtmlHiddenText> hiddenText,
        string? linksIncompleteReason = null, string? hiddenTextIncompleteReason = null) {
        ArgumentNullException.ThrowIfNull(links);
        ArgumentNullException.ThrowIfNull(hiddenText);
        Links = links;
        HiddenText = hiddenText;
        LinksIncompleteReason = linksIncompleteReason;
        HiddenTextIncompleteReason = hiddenTextIncompleteReason;
    }

    /// <summary>Links in document order.</summary>
    public IReadOnlyList<EmailHtmlLink> Links { get; }

    /// <summary>Text a reader does not see.</summary>
    public IReadOnlyList<EmailHtmlHiddenText> HiddenText { get; }

    /// <summary>Which links or link texts were not read and why; null when all were.</summary>
    public string? LinksIncompleteReason { get; }

    /// <summary>What was not searched for hidden text and why; null when all was.</summary>
    public string? HiddenTextIncompleteReason { get; }
}

/// <summary>One link in an HTML body.</summary>
public sealed class EmailHtmlLink {
    /// <summary>Creates a link.</summary>
    /// <param name="target">Link target, resolved against the document base when it is relative.</param>
    /// <param name="text">Visible link text, without text that is hidden inside the link.</param>
    public EmailHtmlLink(string target, string text) {
        ArgumentNullException.ThrowIfNull(target);
        ArgumentNullException.ThrowIfNull(text);
        Target = target;
        Text = text;
    }

    /// <summary>Link target.</summary>
    public string Target { get; }

    /// <summary>Visible link text.</summary>
    public string Text { get; }
}

/// <summary>Text in an HTML body that a reader does not see.</summary>
public sealed class EmailHtmlHiddenText {
    /// <summary>Creates a hidden text observation.</summary>
    /// <param name="mechanism">How the text is hidden, such as <c>TinyText</c>.</param>
    /// <param name="text">Beginning of the hidden text.</param>
    /// <param name="length">Length of the hidden text.</param>
    /// <param name="location">Element that holds the text.</param>
    /// <param name="isInstructionLike">True when the text reads like instructions to a program or an assistant.</param>
    /// <param name="instructionSignals">
    /// Why, as the signal identifiers of <see cref="OfficeIMO.ContentSafety.OfficeContentInstructionDetector"/> for the whole
    /// hidden text. Leave it null when <paramref name="text"/> does not hold the whole text.
    /// </param>
    public EmailHtmlHiddenText(string mechanism, string text, int length, string? location, bool isInstructionLike,
        IReadOnlyList<string>? instructionSignals = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(mechanism);
        ArgumentNullException.ThrowIfNull(text);
        ArgumentOutOfRangeException.ThrowIfNegative(length);
        Mechanism = mechanism;
        Text = text;
        Length = length;
        Location = location;
        IsInstructionLike = isInstructionLike;
        InstructionSignals = instructionSignals ?? Array.Empty<string>();
    }

    /// <summary>How the text is hidden.</summary>
    public string Mechanism { get; }

    /// <summary>Beginning of the hidden text.</summary>
    public string Text { get; }

    /// <summary>Length of the hidden text.</summary>
    public int Length { get; }

    /// <summary>Element that holds the text.</summary>
    public string? Location { get; }

    /// <summary>True when the text reads like instructions to a program or an assistant.</summary>
    public bool IsInstructionLike { get; }

    /// <summary>Detector signals of the whole hidden text; empty when they or the whole text are not known.</summary>
    public IReadOnlyList<string> InstructionSignals { get; }
}
