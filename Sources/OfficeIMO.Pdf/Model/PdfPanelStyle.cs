namespace OfficeIMO.Pdf;

/// <summary>
/// Visual style shared by panel paragraphs and decorated flow elements.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfPanelStyle {
    // Fixed document-format visuals share this panel's first-fragment anchor.
    internal PdfCanvasBlock? AnchoredCanvas { get; set; }
    private double _minimumContentHeight;
    internal double MinimumContentHeight {
        get => _minimumContentHeight;
        set {
            ValidateNonNegativeFiniteValue(value, nameof(MinimumContentHeight), "Panel minimum content height must be non-negative and finite.");
            _minimumContentHeight = value;
        }
    }
    /// <summary>
    /// The share of the height added to reach <see cref="MinimumContentHeight"/> that goes above the content: 0 keeps
    /// the content at the top, 0.5 centers it and 1 places it at the bottom.
    /// </summary>
    internal double ContentAlignment { get; set; }
    private OfficeAlignment _align = OfficeAlignment.Start;
    private global::OfficeIMO.OfficeLength _borderWidth = global::OfficeIMO.OfficeLength.Points(0.5);
    private global::OfficeIMO.OfficeLength _cornerRadius;
    private global::OfficeIMO.OfficeInsets _padding = global::OfficeIMO.OfficeInsets.Uniform(global::OfficeIMO.OfficeLength.Points(6));
    private global::OfficeIMO.OfficeLength _fragmentBottomInset;
    private global::OfficeIMO.OfficeLength? _maxWidth;
    private global::OfficeIMO.OfficeLength _spacingBefore;
    private global::OfficeIMO.OfficeLength _spacingAfter = global::OfficeIMO.OfficeLength.Points(6);
    private PdfPanelBorder? _topBorder;
    private PdfPanelBorder? _rightBorder;
    private PdfPanelBorder? _bottomBorder;
    private PdfPanelBorder? _leftBorder;

    internal double? PaddingTopOverride { get; set; }
    internal double? ContinuationPaddingTopOverride { get; set; }
    /// <summary>The bottom padding of a repeated decoration while its content continues, when only its end takes the whole padding.</summary>
    internal double? ContinuationPaddingBottomOverride { get; set; }
    // A joined frame can restore the preceding separator when a new element
    // starts on a fresh page or column. Continuing an element stays undecorated.
    internal double? FrameStartPaddingTopOverride { get; set; }
    internal PdfPanelBorder? FrameStartTopBorder { get; set; }
    internal bool BorderContinuesWithNext { get; set; }
    /// <summary>This panel continues the one above: their fills and side borders cover the space between them.</summary>
    internal bool JoinsPrevious { get; set; }
    // Paragraph spacing ends at the current frame; it does not create blank
    // content at the top of the next page or column like an explicit spacer.
    internal bool ClipSpacingAfterAtFrameEnd { get; set; }
    /// <summary>Keeps <see cref="SpacingBefore"/> when the panel starts a page or column, as headings do.</summary>
    internal bool ApplySpacingBeforeAtTop { get; set; }
    internal double? PaddingBottomOverride { get; set; }
    // Imported paragraph decoration follows the final line advance even when
    // that advance extends below the frame after its visible text has fitted.
    internal bool AllowTrailingPaddingOverflow { get; set; }
    // Imported paragraph indents may exceed the frame they land in; the insets then shrink to
    // keep a narrow text column, as Word does, or the width that the panel sets, instead of failing the layout.
    internal bool FitInsetsToFrame { get; set; }
    /// <summary>How far the fill and the other borders reach past a side that has no border, as a Word paragraph's do.</summary>
    internal double OpenSideOutset { get; set; }

    /// <summary>The fill's horizontal extent: up to the inner edge of a side border, past an open side by its outset.</summary>
    internal (double X, double Width) GetFillFrame(double x, double width) {
        if (OpenSideOutset <= 0D) return (x, width);
        double left = Outset(_leftBorder), right = Outset(_rightBorder);
        return (x - left, width + left + right);
        double Outset(PdfPanelBorder? border) => border == null ? OpenSideOutset : border.Offset.ToPoints() - border.Width.ToPoints() / 2D;
    }
    /// <summary>Imported document policy releasing <see cref="KeepTogether"/> when the whole container can't fit a page frame, so it flows instead of failing.</summary>
    internal bool KeepTogetherOnlyWhenItFits { get; set; }
    internal double TopPadding => PaddingTopOverride ?? _padding.Top.ToPoints();
    internal double BottomPadding => PaddingBottomOverride ?? _padding.Bottom.ToPoints();
    internal double LeftPadding => _padding.Left.ToPoints();
    internal double RightPadding => _padding.Right.ToPoints();
    internal double HorizontalPadding => LeftPadding + RightPadding;

    /// <summary>Background fill color. Set to null for no fill.</summary>
    public global::OfficeIMO.OfficeColor? Background { get; set; }
    /// <summary>Border color. Set to null for no border.</summary>
    public global::OfficeIMO.OfficeColor? BorderColor { get; set; }
    /// <summary>Border stroke width in points.</summary>
    public global::OfficeIMO.OfficeLength BorderWidth {
        get => _borderWidth;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(BorderWidth), "Panel border width must be a non-negative finite value.");
            _borderWidth = value;
        }
    }
    /// <summary>
    /// Corner radius, in points, for the panel box. Zero (the default) keeps square corners. When set,
    /// the background fill and the uniform border follow rounded corners; per-side border overrides are
    /// clipped to the rounded box so they do not overrun the curve.
    /// </summary>
    public global::OfficeIMO.OfficeLength CornerRadius {
        get => _cornerRadius;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(CornerRadius), "Panel corner radius must be a non-negative finite value.");
            _cornerRadius = value;
        }
    }
    /// <summary>Optional top border override. When set, it overrides the uniform border for this side.</summary>
    public PdfPanelBorder? TopBorder {
        get => _topBorder?.Clone();
        set => _topBorder = value?.Clone();
    }
    /// <summary>Optional right border override. When set, it overrides the uniform border for this side.</summary>
    public PdfPanelBorder? RightBorder {
        get => _rightBorder?.Clone();
        set => _rightBorder = value?.Clone();
    }
    /// <summary>Optional bottom border override. When set, it overrides the uniform border for this side.</summary>
    public PdfPanelBorder? BottomBorder {
        get => _bottomBorder?.Clone();
        set => _bottomBorder = value?.Clone();
    }
    /// <summary>Optional left border override. When set, it overrides the uniform border for this side.</summary>
    public PdfPanelBorder? LeftBorder {
        get => _leftBorder?.Clone();
        set => _leftBorder = value?.Clone();
    }
    internal PdfPanelBorder? TopBorderSnapshot => _topBorder;
    internal PdfPanelBorder? RightBorderSnapshot => _rightBorder;
    internal PdfPanelBorder? BottomBorderSnapshot => _bottomBorder;
    internal PdfPanelBorder? LeftBorderSnapshot => _leftBorder;
    internal bool HasSideBorders => _topBorder != null || _rightBorder != null || _bottomBorder != null || _leftBorder != null;
    /// <summary>Padding between the panel border and its content, per side. Defaults to 6 points on every side.</summary>
    public global::OfficeIMO.OfficeInsets Padding {
        get => _padding;
        set {
            ValidateNonNegativeFiniteValue(value.Left.ToPoints(), nameof(Padding), "Panel padding must be a non-negative finite value.");
            ValidateNonNegativeFiniteValue(value.Top.ToPoints(), nameof(Padding), "Panel padding must be a non-negative finite value.");
            ValidateNonNegativeFiniteValue(value.Right.ToPoints(), nameof(Padding), "Panel padding must be a non-negative finite value.");
            ValidateNonNegativeFiniteValue(value.Bottom.ToPoints(), nameof(Padding), "Panel padding must be a non-negative finite value.");
            _padding = value;
        }
    }
    /// <summary>
    /// When true, each page or column fragment repeats vertical padding and top/bottom borders.
    /// When false, top padding and border belong to the first fragment and bottom padding and border
    /// belong to the final fragment; intermediate fragments retain side borders and background.
    /// </summary>
    public bool RepeatFragmentDecoration { get; set; } = true;

    /// <summary>
    /// Space reserved above the bottom boundary of every panel fragment. This leaves room at a
    /// continuation boundary without shifting the next fragment's first line downward. Closing
    /// vertical padding can occupy this reserved space. The default is zero.
    /// </summary>
    public global::OfficeIMO.OfficeLength FragmentBottomInset {
        get => _fragmentBottomInset;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(FragmentBottomInset), "Panel fragment inset must be a non-negative finite value.");
            _fragmentBottomInset = value;
        }
    }

    /// <summary>Height of the content repeated at the top of each continued fragment.</summary>
    internal double RepeatedContentHeight { get; set; }

    internal double GetFragmentTopPadding(bool isContinuation) => !isContinuation ? TopPadding :
        (RepeatFragmentDecoration ? ContinuationPaddingTopOverride ?? TopPadding : 0D) + RepeatedContentHeight;

    internal double GetFragmentBottomPadding(bool continues) =>
        !continues ? BottomPadding : RepeatFragmentDecoration ? ContinuationPaddingBottomOverride ?? BottomPadding : 0D;

    internal double FragmentPaddingReservation =>
        Math.Max(0D, GetFragmentBottomPadding(continues: true) - FragmentBottomInset.ToPoints());

    internal double FullFragmentPaddingReservation => FragmentPaddingReservation +
        Math.Max(0D, GetFragmentTopPadding(isContinuation: true) - FragmentBottomInset.ToPoints());

    internal double InitialFragmentImageReservation => TopPadding + Math.Max(BottomPadding, FragmentBottomInset.ToPoints());

    internal double GetActiveFragmentImageReservation(bool isContinuation) =>
        Math.Max(0D, BottomPadding - FragmentBottomInset.ToPoints()) + (!RepeatFragmentDecoration && !isContinuation ? TopPadding : 0D);
    /// <summary>Space before the panel's left edge, relative to its containing frame. Negative values extend the frame outward.</summary>
    public OfficeLength LeftInset { get; set; }
    /// <summary>Space after the panel's right edge, relative to its containing frame. Negative values extend the frame outward.</summary>
    public OfficeLength RightInset { get; set; }
    /// <summary>Optional maximum width for the panel box (points). When set, the box can be centered or right-aligned.</summary>
    public global::OfficeIMO.OfficeLength? MaxWidth {
        get => _maxWidth;
        set {
            ValidateOptionalPositiveFiniteValue(value?.ToPoints(), nameof(MaxWidth), "Panel maximum width must be a positive finite value.");
            _maxWidth = value;
        }
    }
    /// <summary>Horizontal alignment of the panel box within the content area.</summary>
    public OfficeAlignment Alignment {
        get => Guard.LeftCenterRightAlign(_align, nameof(Alignment), "Panel box");
        set {
            Guard.LeftCenterRightAlign(value, nameof(Alignment), "Panel box");
            _align = value;
        }
    }
    /// <summary>The alignment as authored: Start and End follow the content direction.</summary>
    internal OfficeAlignment LogicalAlignment => _align;
    /// <summary>Vertical space before the panel in the surrounding document flow, in points.</summary>
    public global::OfficeIMO.OfficeLength SpacingBefore {
        get => _spacingBefore;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(SpacingBefore), "Panel spacing before must be a non-negative finite value.");
            _spacingBefore = value;
        }
    }
    /// <summary>Vertical space after the panel in the surrounding document flow, in points.</summary>
    public global::OfficeIMO.OfficeLength SpacingAfter {
        get => _spacingAfter;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(SpacingAfter), "Panel spacing after must be a non-negative finite value.");
            _spacingAfter = value;
        }
    }
    /// <summary>When true, the entire panel is kept on one page; otherwise it can split across pages.</summary>
    public bool KeepTogether { get; set; }
    /// <summary>When true, the panel moves to the next page when it would otherwise be separated from the following flow block.</summary>
    public bool KeepWithNext { get; set; }

    /// <summary>
    /// Shadow behind the panel box, or null for none. It never shows through the box, and each page or column part has its own.
    /// Without <see cref="RepeatFragmentDecoration"/>, the edges where a break cuts the panel cast none.
    /// Offsets, blur and spread are in points; positive offsets move the shadow right and down, and a negative spread makes it smaller
    /// than the box. It takes no room in the layout and moves no page break.
    /// </summary>
    public OfficeIMO.Drawing.OfficeShadow? Shadow { get; set; }
    /// <summary>Creates a copy of this panel style.</summary>
    public PdfPanelStyle Clone() {
        return new PdfPanelStyle {
            Background = Background,
            Shadow = Shadow,
            BorderColor = BorderColor,
            PaddingTopOverride = PaddingTopOverride,
            ContinuationPaddingTopOverride = ContinuationPaddingTopOverride,
            ContinuationPaddingBottomOverride = ContinuationPaddingBottomOverride,
            FrameStartPaddingTopOverride = FrameStartPaddingTopOverride,
            FrameStartTopBorder = FrameStartTopBorder?.Clone(),
            BorderContinuesWithNext = BorderContinuesWithNext,
            JoinsPrevious = JoinsPrevious,
            ClipSpacingAfterAtFrameEnd = ClipSpacingAfterAtFrameEnd,
            ApplySpacingBeforeAtTop = ApplySpacingBeforeAtTop,
            PaddingBottomOverride = PaddingBottomOverride,
            AllowTrailingPaddingOverflow = AllowTrailingPaddingOverflow,
            FitInsetsToFrame = FitInsetsToFrame,
            OpenSideOutset = OpenSideOutset,
            KeepTogetherOnlyWhenItFits = KeepTogetherOnlyWhenItFits,
            BorderWidth = BorderWidth,
            CornerRadius = CornerRadius,
            TopBorder = _topBorder,
            RightBorder = _rightBorder,
            BottomBorder = _bottomBorder,
            LeftBorder = _leftBorder,
            Padding = Padding,
            RepeatFragmentDecoration = RepeatFragmentDecoration,
            FragmentBottomInset = FragmentBottomInset,
            LeftInset = LeftInset,
            RightInset = RightInset,
            MaxWidth = MaxWidth,
            Alignment = _align,
            SpacingBefore = SpacingBefore,
            SpacingAfter = SpacingAfter,
            KeepTogether = KeepTogether,
            KeepWithNext = KeepWithNext,
            AnchoredCanvas = AnchoredCanvas,
            MinimumContentHeight = MinimumContentHeight,
            RepeatedContentHeight = RepeatedContentHeight,
            ContentAlignment = ContentAlignment
        };
    }

    private static void ValidateNonNegativeFiniteValue(double value, string paramName, string message) {
        if (value < 0 || double.IsNaN(value) || double.IsInfinity(value)) {
            throw new System.ArgumentException(message, paramName);
        }
    }

    private static void ValidateOptionalPositiveFiniteValue(double? value, string paramName, string message) {
        if (value.HasValue && (value.Value <= 0 || double.IsNaN(value.Value) || double.IsInfinity(value.Value))) {
            throw new System.ArgumentException(message, paramName);
        }
    }
}
