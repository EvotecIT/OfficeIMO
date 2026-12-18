namespace OfficeIMO.IWork;

public sealed partial class IWorkPagesDocument {
    /// <summary>Gets the immutable left header run, or null when headers are disabled.</summary>
    public IWorkTextRunData? Header { get; private set; }
    /// <summary>Gets the immutable left footer run, or null when footers are disabled.</summary>
    public IWorkTextRunData? Footer { get; private set; }
    internal float HeaderDistancePoints { get; private set; }
    /// <summary>Gets the native header distance from the page's top edge.</summary>
    public OfficeLength HeaderDistance => IWorkUnits.FromPoints(HeaderDistancePoints);
    internal float FooterDistancePoints { get; private set; }
    /// <summary>Gets the native footer distance from the page's bottom edge.</summary>
    public OfficeLength FooterDistance => IWorkUnits.FromPoints(FooterDistancePoints);

    /// <summary>Sets one left-aligned header paragraph for every page in the document's single section.</summary>
    /// <remarks>Text must contain at least one character and uses one font and color. Line breaks, tabs, page-number fields and alternate-page templates are not authored.
    /// The distance must be nonnegative and smaller than the top body margin. Native wrapping depends on fonts and text width. An unset font size is 12 points and an unset distance 36 points.</remarks>
    [PowerForge.Fluent.FluentMutator]
    internal void SetHeader(string text, string fontFamily = "Arial", OfficeLength? fontSize = null,
        OfficeColor? color = null, OfficeLength? distance = null) =>
        SetHeader(new IWorkTextRunData(text, fontFamily, fontSize ?? OfficeLength.Points(12), color), distance);

    /// <summary>Sets a snapshot of one immutable character run as the left header for every page.</summary>
    /// <remarks>Supports the run's decorations. The same single-paragraph and distance bounds as the string overload apply. An unset distance is 36 points.</remarks>
    [PowerForge.Fluent.FluentMutator]
    internal void SetHeader(IWorkTextRunData run, OfficeLength? distance = null) {
        ValidatePageText(run, IWorkUnits.ToPoints(distance, 36f), TopMarginPoints);
        Header = run; HeaderDistancePoints = IWorkUnits.ToPoints(distance, 36f);
    }

    /// <summary>Sets one left-aligned footer paragraph for every page in the document's single section.</summary>
    /// <remarks>Text must contain at least one character and uses one font and color. Line breaks, tabs, page-number fields and alternate-page templates are not authored.
    /// The distance must be nonnegative and smaller than the bottom body margin. Native wrapping depends on fonts and text width. An unset font size is 12 points and an unset distance 36 points.</remarks>
    [PowerForge.Fluent.FluentMutator]
    internal void SetFooter(string text, string fontFamily = "Arial", OfficeLength? fontSize = null,
        OfficeColor? color = null, OfficeLength? distance = null) =>
        SetFooter(new IWorkTextRunData(text, fontFamily, fontSize ?? OfficeLength.Points(12), color), distance);

    /// <summary>Sets a snapshot of one immutable character run as the left footer for every page.</summary>
    /// <remarks>Supports the run's decorations. The same single-paragraph and distance bounds as the string overload apply. An unset distance is 36 points.</remarks>
    [PowerForge.Fluent.FluentMutator]
    internal void SetFooter(IWorkTextRunData run, OfficeLength? distance = null) {
        ValidatePageText(run, IWorkUnits.ToPoints(distance, 36f), BottomMarginPoints);
        Footer = run; FooterDistancePoints = IWorkUnits.ToPoints(distance, 36f);
    }

    /// <summary>Disables the header and clears its text and distance.</summary>
    public void ClearHeader() { Header = null; HeaderDistancePoints = 0; }
    /// <summary>Disables the footer and clears its text and distance.</summary>
    public void ClearFooter() { Footer = null; FooterDistancePoints = 0; }

    private static void ValidatePageText(IWorkTextRunData run, float distance, float bodyMargin) {
        ArgumentNullException.ThrowIfNull(run);
        if (run.Text.Length == 0)
            throw new ArgumentException("Header and footer text must contain at least one character; clear the area to disable it.", nameof(run));
        if (run.Text.IndexOfAny(new[] { '\n', '\t', '\u2028', '\u2029' }) >= 0)
            throw new ArgumentException("A header or footer run cannot contain line breaks or tabs.", nameof(run));
        IWorkCreationValidation.ValidateFinite(distance, nameof(distance));
        if (distance < 0 || distance >= bodyMargin)
            throw new ArgumentOutOfRangeException(nameof(distance), "The page-text distance must lie inside its body margin.");
    }
}
