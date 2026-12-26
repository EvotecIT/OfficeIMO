namespace OfficeIMO.Rtf;

/// <summary>
/// Document-level RTF settings that are not tied to page setup or body content.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfDocumentSettings {
    /// <summary>Document character set declaration represented by <c>\ansi</c>, <c>\mac</c>, <c>\pc</c>, or <c>\pca</c>.</summary>
    public RtfDocumentCharacterSet? CharacterSet { get; set; }

    /// <summary>ANSI code page represented by <c>\ansicpg</c>.</summary>
    public int? AnsiCodePage { get; set; }

    /// <summary>Default alternate character count after Unicode escapes, represented by <c>\uc</c>.</summary>
    public int? UnicodeSkipCount { get; set; }

    /// <summary>Default font id represented by <c>\deff</c>.</summary>
    public int? DefaultFontId { get; set; }

    /// <summary>Default tab width, represented by <c>\deftab</c>.</summary>
    public OfficeLength? DefaultTabWidth { get; set; }

    /// <summary>Default document language LCID represented by <c>\deflang</c>.</summary>
    public int? DefaultLanguageId { get; set; }

    /// <summary>Default Far East language LCID represented by <c>\deflangfe</c>.</summary>
    public int? DefaultFarEastLanguageId { get; set; }

    /// <summary>Default alternate language LCID represented by <c>\adeflang</c>.</summary>
    public int? DefaultAlternateLanguageId { get; set; }

    /// <summary>View kind value represented by <c>\viewkind</c>.</summary>
    public int? ViewKind { get; set; }

    /// <summary>View scale percentage represented by <c>\viewscale</c>.</summary>
    public int? ViewScale { get; set; }

    /// <summary>Zoom kind value represented by <c>\viewzk</c>.</summary>
    public int? ZoomKind { get; set; }

    /// <summary>View backspace behavior represented by <c>\viewbksp</c>.</summary>
    public int? ViewBackspaceBehavior { get; set; }

    /// <summary>Whether widow/orphan control is explicitly enabled or disabled.</summary>
    public bool? WidowOrphanControl { get; set; }

    /// <summary>Whether automatic hyphenation is explicitly enabled or disabled.</summary>
    public bool? AutoHyphenation { get; set; }

    /// <summary>Whether words in all caps may be hyphenated, represented by <c>\hyphcaps</c>.</summary>
    public bool? HyphenateCaps { get; set; }

    /// <summary>Maximum number of consecutive hyphenated lines represented by <c>\hyphconsec</c>.</summary>
    public int? ConsecutiveHyphenLimit { get; set; }

    /// <summary>Hyphenation hot zone represented by <c>\hyphhotz</c>.</summary>
    public OfficeLength? HyphenationZone { get; set; }

    /// <summary>Whether odd and even pages use different headers and footers (<c>\facingp</c>), or null when not set.</summary>
    public bool? DifferentOddAndEvenPages { get; set; }

    /// <summary>Whether mirrored margins are explicitly enabled or disabled.</summary>
    public bool? MirrorMargins { get; set; }

    /// <summary>Whether form protection is explicitly enabled or disabled.</summary>
    public bool? FormProtection { get; set; }

    /// <summary>Whether revision protection is explicitly enabled or disabled.</summary>
    public bool? RevisionProtection { get; set; }

    /// <summary>Whether annotation protection is explicitly enabled or disabled.</summary>
    public bool? AnnotationProtection { get; set; }

    /// <summary>Whether read-only protection is explicitly enabled or disabled.</summary>
    public bool? ReadOnlyProtection { get; set; }

    /// <summary>Whether any RTF editing-protection flag is enabled.</summary>
    /// <remarks>RTF protection flags are editing restrictions and do not encrypt document content.</remarks>
    public bool HasEditingProtection => FormProtection == true || RevisionProtection == true ||
        AnnotationProtection == true || ReadOnlyProtection == true;

    /// <summary>Whether this model represents encrypted RTF content.</summary>
    /// <remarks>RTF editing-protection flags are not content encryption; OfficeIMO.Rtf does not expose encrypted content.</remarks>
    public bool IsContentEncrypted => false;

    /// <summary>Whether revision marking is enabled, represented by <c>\revisions</c>.</summary>
    public bool? TrackRevisions { get; set; }

    /// <summary>Revision text display style represented by <c>\revprop</c>.</summary>
    public int? RevisionDisplayStyle { get; set; }

    /// <summary>Revision bar placement represented by <c>\revbar</c>.</summary>
    public int? RevisionBarPlacement { get; set; }

    /// <summary>Drawing grid horizontal spacing represented by <c>\dghspace</c>.</summary>
    public OfficeLength? DrawingGridHorizontalSpacing { get; set; }

    /// <summary>Drawing grid vertical spacing represented by <c>\dgvspace</c>.</summary>
    public OfficeLength? DrawingGridVerticalSpacing { get; set; }

    /// <summary>Drawing grid horizontal origin represented by <c>\dghorigin</c>.</summary>
    public OfficeLength? DrawingGridHorizontalOrigin { get; set; }

    /// <summary>Drawing grid vertical origin represented by <c>\dgvorigin</c>.</summary>
    public OfficeLength? DrawingGridVerticalOrigin { get; set; }

    /// <summary>Drawing grid horizontal display frequency represented by <c>\dghshow</c>.</summary>
    public int? DrawingGridHorizontalShow { get; set; }

    /// <summary>Drawing grid vertical display frequency represented by <c>\dgvshow</c>.</summary>
    public int? DrawingGridVerticalShow { get; set; }

    /// <summary>Whether drawing objects snap to the document grid, represented by <c>\dgsnap</c>.</summary>
    public bool? SnapToDrawingGrid { get; set; }

    /// <summary>Whether drawing grid origin uses page margins, represented by <c>\dgmargin</c>.</summary>
    public bool? DrawingGridUsesMargins { get; set; }

    /// <summary>Document default text direction represented by <c>\ltrdoc</c> or <c>\rtldoc</c>.</summary>
    public RtfTextDirection? Direction { get; set; }

    /// <summary>Sets the default tab width.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocumentSettings SetDefaultTabWidth(OfficeLength? value) {
        if (value < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(value), "Default tab width cannot be negative.");
        DefaultTabWidth = value;
        return this;
    }

    /// <summary>Sets the document character set declaration and optional ANSI code page.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocumentSettings SetCharacterSet(RtfDocumentCharacterSet characterSet, int? ansiCodePage = null) {
        ValidateNonNegative(ansiCodePage, nameof(ansiCodePage));
        CharacterSet = characterSet;
        AnsiCodePage = ansiCodePage;
        return this;
    }

    /// <summary>Sets the default font id from the document font table.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocumentSettings SetDefaultFont(int fontId) {
        if (fontId < 0) throw new ArgumentOutOfRangeException(nameof(fontId), "Default font id cannot be negative.");
        DefaultFontId = fontId;
        return this;
    }

    /// <summary>Sets the document default alternate character count after Unicode escapes (0 through 8).</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocumentSettings SetUnicodeSkipCount(int? value) {
        if (value < 0 || value > RtfTextEncoding.MaxUnicodeFallbackCharacterCount)
            throw new ArgumentOutOfRangeException(nameof(value),
                $"Unicode skip count must be between 0 and {RtfTextEncoding.MaxUnicodeFallbackCharacterCount}.");
        UnicodeSkipCount = value;
        return this;
    }

    /// <summary>Sets the default document language LCID.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocumentSettings SetDefaultLanguage(int languageId) {
        if (languageId < 0) throw new ArgumentOutOfRangeException(nameof(languageId), "Language id cannot be negative.");
        DefaultLanguageId = languageId;
        return this;
    }

    /// <summary>Sets the default Far East document language LCID.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocumentSettings SetDefaultFarEastLanguage(int languageId) {
        if (languageId < 0) throw new ArgumentOutOfRangeException(nameof(languageId), "Language id cannot be negative.");
        DefaultFarEastLanguageId = languageId;
        return this;
    }

    /// <summary>Sets the default alternate document language LCID.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocumentSettings SetDefaultAlternateLanguage(int languageId) {
        if (languageId < 0) throw new ArgumentOutOfRangeException(nameof(languageId), "Language id cannot be negative.");
        DefaultAlternateLanguageId = languageId;
        return this;
    }

    /// <summary>Sets the document view controls.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocumentSettings SetView(int? kind = null, int? scale = null, int? zoomKind = null, int? backspaceBehavior = null) {
        ValidateNonNegative(kind, nameof(kind));
        ValidateNonNegative(scale, nameof(scale));
        ValidateNonNegative(zoomKind, nameof(zoomKind));
        ValidateNonNegative(backspaceBehavior, nameof(backspaceBehavior));
        ViewKind = kind;
        ViewScale = scale;
        ZoomKind = zoomKind;
        ViewBackspaceBehavior = backspaceBehavior;
        return this;
    }

    /// <summary>Sets document-level automatic hyphenation controls.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocumentSettings SetHyphenation(bool? automatic = null, bool? caps = null, int? consecutiveLimit = null, OfficeLength? zone = null) {
        ValidateNonNegative(consecutiveLimit, nameof(consecutiveLimit));
        ValidateNonNegative(zone, nameof(zone));
        AutoHyphenation = automatic;
        HyphenateCaps = caps;
        ConsecutiveHyphenLimit = consecutiveLimit;
        HyphenationZone = zone;
        return this;
    }

    /// <summary>Sets protection-related flags.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocumentSettings SetProtection(bool? forms = null, bool? revisions = null, bool? annotations = null, bool? readOnly = null) {
        FormProtection = forms;
        RevisionProtection = revisions;
        AnnotationProtection = annotations;
        ReadOnlyProtection = readOnly;
        return this;
    }

    /// <summary>Sets revision-marking display controls.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocumentSettings SetRevisionTracking(bool? enabled = null, int? displayStyle = null, int? barPlacement = null) {
        ValidateNonNegative(displayStyle, nameof(displayStyle));
        ValidateNonNegative(barPlacement, nameof(barPlacement));
        TrackRevisions = enabled;
        RevisionDisplayStyle = displayStyle;
        RevisionBarPlacement = barPlacement;
        return this;
    }

    /// <summary>Sets document-level drawing grid controls.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocumentSettings SetDrawingGrid(
        OfficeLength? horizontalSpacing = null,
        OfficeLength? verticalSpacing = null,
        OfficeLength? horizontalOrigin = null,
        OfficeLength? verticalOrigin = null,
        int? horizontalShow = null,
        int? verticalShow = null,
        bool? snapToGrid = null,
        bool? useMargins = null) {
        ValidateNonNegative(horizontalSpacing, nameof(horizontalSpacing));
        ValidateNonNegative(verticalSpacing, nameof(verticalSpacing));
        ValidateNonNegative(horizontalOrigin, nameof(horizontalOrigin));
        ValidateNonNegative(verticalOrigin, nameof(verticalOrigin));
        ValidateNonNegative(horizontalShow, nameof(horizontalShow));
        ValidateNonNegative(verticalShow, nameof(verticalShow));
        DrawingGridHorizontalSpacing = horizontalSpacing;
        DrawingGridVerticalSpacing = verticalSpacing;
        DrawingGridHorizontalOrigin = horizontalOrigin;
        DrawingGridVerticalOrigin = verticalOrigin;
        DrawingGridHorizontalShow = horizontalShow;
        DrawingGridVerticalShow = verticalShow;
        SnapToDrawingGrid = snapToGrid;
        DrawingGridUsesMargins = useMargins;
        return this;
    }

    /// <summary>Sets the document default text direction.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfDocumentSettings SetDirection(RtfTextDirection? direction) {
        Direction = direction;
        return this;
    }

    /// <summary>Whether the space between two paragraphs is the larger of their distances instead of the sum.</summary>
    internal bool? CollapsesParagraphSpacing { get; set; }

    internal bool HasAnyValue =>
        CollapsesParagraphSpacing.HasValue ||
        NoteMode.HasValue ||
        CharacterSet.HasValue ||
        AnsiCodePage.HasValue ||
        UnicodeSkipCount.HasValue ||
        DefaultFontId.HasValue ||
        DefaultTabWidthTwips.HasValue ||
        DefaultLanguageId.HasValue ||
        DefaultFarEastLanguageId.HasValue ||
        DefaultAlternateLanguageId.HasValue ||
        ViewKind.HasValue ||
        ViewScale.HasValue ||
        ZoomKind.HasValue ||
        ViewBackspaceBehavior.HasValue ||
        WidowOrphanControl.HasValue ||
        AutoHyphenation.HasValue ||
        HyphenateCaps.HasValue ||
        ConsecutiveHyphenLimit.HasValue ||
        HyphenationZoneTwips.HasValue ||
        DifferentOddAndEvenPages.HasValue ||
        MirrorMargins.HasValue ||
        FormProtection.HasValue ||
        RevisionProtection.HasValue ||
        AnnotationProtection.HasValue ||
        ReadOnlyProtection.HasValue ||
        TrackRevisions.HasValue ||
        RevisionDisplayStyle.HasValue ||
        RevisionBarPlacement.HasValue ||
        DrawingGridHorizontalSpacingTwips.HasValue ||
        DrawingGridVerticalSpacingTwips.HasValue ||
        DrawingGridHorizontalOriginTwips.HasValue ||
        DrawingGridVerticalOriginTwips.HasValue ||
        DrawingGridHorizontalShow.HasValue ||
        DrawingGridVerticalShow.HasValue ||
        SnapToDrawingGrid.HasValue ||
        DrawingGridUsesMargins.HasValue ||
        Direction.HasValue;

    private static void ValidateNonNegative(OfficeLength? value, string parameterName) {
        if (value.HasValue && (value.Value < OfficeLength.Zero || value.Value.ToTwips() > int.MaxValue)) {
            throw new ArgumentOutOfRangeException(parameterName, "RTF document setting must be non-negative and fit RTF's range.");
        }
    }

    private static void ValidateNonNegative(int? value, string parameterName) {
        if (value.HasValue && value.Value < 0) {
            throw new ArgumentOutOfRangeException(parameterName, "Document setting cannot be negative.");
        }
    }
}
