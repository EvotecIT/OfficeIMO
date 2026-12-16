using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfTheme {
    private const double HeadingLineHeight = 1.15D;
    private const double ListItemSpacingRatio = 0.5D;

    /// <summary>
    /// Creates PDF composition defaults from a cross-format <see cref="OfficeTheme"/>: the type scale and heading
    /// colour for headings, the theme table style with an accent header rule and hairline rows, list indentation with
    /// accent bullets, and paragraph spacing from the theme rhythm.
    /// </summary>
    /// <param name="theme">Theme that supplies colours, sizes and spacing.</param>
    public static PdfTheme FromOfficeTheme(OfficeTheme theme) {
        Guard.NotNull(theme, nameof(theme));
        OfficeColor accent = Resolve(theme.Palette.Accent1, theme);
        double paragraphAfter = theme.Spacing.ParagraphAfter.ToPoints();

        return new PdfTheme {
            TextStyle = new PdfTextStyle {
                Font = ResolveStandardFont(theme.Fonts.Body.Family),
                FontSize = theme.TypeScale.Body,
                Color = Resolve(theme.Palette.Text, theme)
            },
            ParagraphStyle = new PdfParagraphStyle {
                LineHeight = theme.TextStyle.LineSpacing,
                SpacingBefore = theme.Spacing.ParagraphBefore,
                SpacingAfter = global::OfficeIMO.OfficeLength.Points(paragraphAfter),
                WidowControl = true
            },
            HeadingStyles = new PdfHeadingStyles {
                Level1 = CreateHeadingStyle(theme, 1),
                Level2 = CreateHeadingStyle(theme, 2),
                Level3 = CreateHeadingStyle(theme, 3)
            },
            ListStyle = new PdfListStyle {
                IndentStart = theme.Spacing.ListIndent,
                MarkerGap = global::OfficeIMO.OfficeLength.Points(theme.TypeScale.Body.ToPoints() * 0.5D),
                MarkerColor = accent,
                ItemSpacing = global::OfficeIMO.OfficeLength.Points(paragraphAfter * ListItemSpacingRatio),
                SpacingAfter = global::OfficeIMO.OfficeLength.Points(paragraphAfter)
            },
            TableStyle = CreateTableStyle(theme, paragraphAfter),
            PdfPanelStyle = new PdfPanelStyle {
                Background = Resolve(theme.Surfaces.Surface, theme),
                BorderColor = Resolve(theme.Surfaces.Rule, theme),
                BorderWidth = theme.TableStyle.BorderWidth,
                Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(theme.TableStyle.CellPadding.ToPoints() * 2D), global::OfficeIMO.OfficeLength.Points(theme.TableStyle.CellPadding.ToPoints() * 1.4D), global::OfficeIMO.OfficeLength.Points(theme.TableStyle.CellPadding.ToPoints() * 2D), global::OfficeIMO.OfficeLength.Points(theme.TableStyle.CellPadding.ToPoints() * 1.4D)),
                SpacingBefore = theme.Spacing.ParagraphBefore,
                SpacingAfter = global::OfficeIMO.OfficeLength.Points(paragraphAfter),
                KeepTogether = true
            },
            HorizontalRuleStyle = new PdfHorizontalRuleStyle {
                Color = Resolve(theme.Surfaces.Rule, theme),
                Thickness = theme.TableStyle.BorderWidth,
                SpacingBefore = global::OfficeIMO.OfficeLength.Points(paragraphAfter * 0.5D),
                SpacingAfter = global::OfficeIMO.OfficeLength.Points(paragraphAfter)
            }
        };
    }

    internal static PdfTableStyle CreateTableStyle(OfficeTheme theme, double spacingAfter) {
        double padding = theme.TableStyle.CellPadding.ToPoints();
        OfficeColor border = Resolve(theme.TableStyle.BorderColor, theme);
        OfficeColor text = Resolve(theme.Palette.Text, theme);
        OfficeThemeRule headerRule = theme.TableStyle.HeaderRule;
        return new PdfTableStyle {
            HeaderFill = Resolve(theme.TableStyle.HeaderFill, theme),
            HeaderTextColor = Resolve(theme.TableStyle.HeaderText, theme),
            HeaderBold = theme.TableStyle.HeaderBold,
            TextColor = text,
            BandedRowFill = theme.TableStyle.Banding ? Resolve(theme.TableStyle.BandFill, theme) : null,
            BorderColor = theme.TableStyle.BorderMode == OfficeThemeTableBorderMode.Grid ? border : null,
            BorderWidth = theme.TableStyle.BorderMode == OfficeThemeTableBorderMode.Grid ? theme.TableStyle.BorderWidth : global::OfficeIMO.OfficeLength.Zero,
            RowSeparatorColor = theme.TableStyle.BorderMode == OfficeThemeTableBorderMode.None ? null : border,
            RowSeparatorWidth = theme.TableStyle.BorderMode == OfficeThemeTableBorderMode.None ? global::OfficeIMO.OfficeLength.Zero : theme.TableStyle.BorderWidth,
            HeaderSeparatorColor = headerRule.IsVisible ? Resolve(headerRule.Color, theme) : null,
            HeaderSeparatorWidth = headerRule.IsVisible ? headerRule.Width : global::OfficeIMO.OfficeLength.Zero,
            FooterSeparatorColor = text,
            FooterSeparatorWidth = headerRule.IsVisible ? headerRule.Width : theme.TableStyle.BorderWidth,
            CellPaddingTop = theme.TableStyle.CellPadding,
            CellPaddingBottom = theme.TableStyle.CellPadding,
            CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(padding * 1.4D),
            CellPaddingRight = global::OfficeIMO.OfficeLength.Points(padding * 1.4D),
            FontSize = global::OfficeIMO.OfficeLength.Points(System.Math.Max(1D, theme.TypeScale.Body.ToPoints() - 1D)),
            HeaderFontSize = global::OfficeIMO.OfficeLength.Points(System.Math.Max(1D, theme.TypeScale.Body.ToPoints() - 1D)),
            SpacingBefore = theme.Spacing.ParagraphBefore,
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(spacingAfter),
            AutoFitColumns = true,
            RightAlignNumeric = true,
            CaptionColor = Resolve(theme.Palette.TextMuted, theme),
            CaptionFontSize = theme.TypeScale.Caption
        };
    }

    /// <summary>Projects one authored heading role, retaining levels 7–9 at the sixth visual size.</summary>
    internal static PdfHeadingStyle CreateHeadingStyle(OfficeTheme theme, int level) {
        int visualLevel = System.Math.Min(6, System.Math.Max(1, level));
        OfficeLength size = visualLevel switch {
            1 => theme.TypeScale.Heading1,
            2 => theme.TypeScale.Heading2,
            3 => theme.TypeScale.Heading3,
            4 => theme.TypeScale.Heading4,
            5 => theme.TypeScale.Heading5,
            _ => theme.TypeScale.Heading6
        };
        OfficeThemeParagraphSpacing spacing = theme.TextStyle.GetHeadingSpacing(visualLevel);
        var style = new PdfHeadingStyle {
            FontSize = size,
            LineHeight = HeadingLineHeight,
            SpacingBefore = spacing.Before,
            SpacingAfter = spacing.After,
            Bold = theme.TextStyle.HeadingBold,
            Color = Resolve(theme.TextStyle.HeadingColor, theme),
            KeepWithNext = true
        };
        ApplyThemeHeadingFont(theme, style);
        return style;
    }

    internal static void ApplyThemeHeadingFont(OfficeTheme theme, PdfHeadingStyle style) {
        if (string.Equals(theme.Fonts.Heading.Family, theme.Fonts.Body.Family, StringComparison.OrdinalIgnoreCase)) return;
        style.FontFamily = theme.Fonts.Heading.Family;
        style.Font = ResolveStandardFont(theme.Fonts.Heading.Family);
    }

    // Embedding remains with the existing explicit PDF font APIs.
    internal static PdfStandardFont ResolveStandardFont(string family) =>
        OfficeDocumentFontSubstitutions.ClassifyGenericFamily(family) switch {
            "serif" => PdfStandardFont.TimesRoman,
            "monospace" => PdfStandardFont.Courier,
            _ => PdfStandardFont.Helvetica
        };

    internal static OfficeColor Resolve(OfficeColor color, OfficeTheme theme) =>
        color.IsThemeRole ? color.Resolve(theme) : color;
}
