namespace OfficeIMO.Rtf;

// Readers, writers and converters work in the units the RTF controls carry. These views translate them to the public lengths;
// a twip is 635 EMUs and a half-point 6350, so whole native values survive both directions unchanged.

internal static class RtfNativeUnits {
    internal static OfficeLength FromTwips(int value) => OfficeLength.Emus(value * 635L);

    internal static OfficeLength? FromTwips(int? value) => value.HasValue ? FromTwips(value.Value) : null;

    internal static int Twips(OfficeLength value) => checked((int)value.ToTwips());

    internal static int? Twips(OfficeLength? value) => value.HasValue ? Twips(value.Value) : null;

    internal static OfficeLength? FromHalfPoints(int? value) => value.HasValue ? OfficeLength.Emus(value.Value * 6350L) : null;

    internal static int? HalfPoints(OfficeLength? value) => value.HasValue ? checked((int)value.Value.ToHalfPoints()) : null;

    // Page border spacing (\brsp after \pgbrdr*) is counted in whole points.
    internal static OfficeLength? FromWholePoints(int? value) => value.HasValue ? OfficeLength.Emus(value.Value * 12700L) : null;

    internal static int? WholePoints(OfficeLength? value) => value.HasValue ? checked((int)Math.Round(value.Value.ToEmus() / 12700m, MidpointRounding.AwayFromZero)) : null;

    internal static OfficeLength? FromPoints(double? value) => value.HasValue ? OfficeLength.Points(value.Value) : null;
}

public sealed partial class RtfDocumentSettings {
    internal int? DefaultTabWidthTwips { get => RtfNativeUnits.Twips(DefaultTabWidth); set => DefaultTabWidth = RtfNativeUnits.FromTwips(value); }

    internal int? HyphenationZoneTwips { get => RtfNativeUnits.Twips(HyphenationZone); set => HyphenationZone = RtfNativeUnits.FromTwips(value); }

    internal int? DrawingGridHorizontalSpacingTwips { get => RtfNativeUnits.Twips(DrawingGridHorizontalSpacing); set => DrawingGridHorizontalSpacing = RtfNativeUnits.FromTwips(value); }

    internal int? DrawingGridVerticalSpacingTwips { get => RtfNativeUnits.Twips(DrawingGridVerticalSpacing); set => DrawingGridVerticalSpacing = RtfNativeUnits.FromTwips(value); }

    internal int? DrawingGridHorizontalOriginTwips { get => RtfNativeUnits.Twips(DrawingGridHorizontalOrigin); set => DrawingGridHorizontalOrigin = RtfNativeUnits.FromTwips(value); }

    internal int? DrawingGridVerticalOriginTwips { get => RtfNativeUnits.Twips(DrawingGridVerticalOrigin); set => DrawingGridVerticalOrigin = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfFormFieldData {
    internal int? CheckBoxSizeHalfPoints { get => RtfNativeUnits.HalfPoints(CheckBoxSize); set => CheckBoxSize = RtfNativeUnits.FromHalfPoints(value); }
}

public sealed partial class RtfImage {
    internal int? DesiredWidthTwips { get => RtfNativeUnits.Twips(DesiredWidth); set => DesiredWidth = RtfNativeUnits.FromTwips(value); }

    internal int? DesiredHeightTwips { get => RtfNativeUnits.Twips(DesiredHeight); set => DesiredHeight = RtfNativeUnits.FromTwips(value); }

    internal int? CropLeftTwips { get => RtfNativeUnits.Twips(CropLeft); set => CropLeft = RtfNativeUnits.FromTwips(value); }

    internal int? CropTopTwips { get => RtfNativeUnits.Twips(CropTop); set => CropTop = RtfNativeUnits.FromTwips(value); }

    internal int? CropRightTwips { get => RtfNativeUnits.Twips(CropRight); set => CropRight = RtfNativeUnits.FromTwips(value); }

    internal int? CropBottomTwips { get => RtfNativeUnits.Twips(CropBottom); set => CropBottom = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfLegacyNumbering {
    internal int? IndentTwips { get => RtfNativeUnits.Twips(Indent); set => Indent = RtfNativeUnits.FromTwips(value); }

    internal int? SpaceTwips { get => RtfNativeUnits.Twips(Space); set => Space = RtfNativeUnits.FromTwips(value); }

    internal int? FontSizeHalfPoints { get => RtfNativeUnits.HalfPoints(FontSize); set => FontSize = RtfNativeUnits.FromHalfPoints(value); }
}

public sealed partial class RtfLineNumbering {
    internal int? DistanceFromTextTwips { get => RtfNativeUnits.Twips(DistanceFromText); set => DistanceFromText = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfListLevel {
    internal int? SpaceTwips { get => RtfNativeUnits.Twips(Space); set => Space = RtfNativeUnits.FromTwips(value); }

    internal int? IndentTwips { get => RtfNativeUnits.Twips(Indent); set => Indent = RtfNativeUnits.FromTwips(value); }

    internal int? LeftIndentTwips { get => RtfNativeUnits.Twips(IndentStart); set => IndentStart = RtfNativeUnits.FromTwips(value); }

    internal int? FirstLineIndentTwips { get => RtfNativeUnits.Twips(FirstLineIndent); set => FirstLineIndent = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfPageSetup {
    internal int? PaperWidthTwips { get => RtfNativeUnits.Twips(PaperWidth); set => PaperWidth = RtfNativeUnits.FromTwips(value); }

    internal int? PaperHeightTwips { get => RtfNativeUnits.Twips(PaperHeight); set => PaperHeight = RtfNativeUnits.FromTwips(value); }

    internal int? MarginLeftTwips { get => RtfNativeUnits.Twips(Margins.Left); set => Margins.Left = RtfNativeUnits.FromTwips(value); }

    internal int? MarginRightTwips { get => RtfNativeUnits.Twips(Margins.Right); set => Margins.Right = RtfNativeUnits.FromTwips(value); }

    internal int? MarginTopTwips { get => RtfNativeUnits.Twips(Margins.Top); set => Margins.Top = RtfNativeUnits.FromTwips(value); }

    internal int? MarginBottomTwips { get => RtfNativeUnits.Twips(Margins.Bottom); set => Margins.Bottom = RtfNativeUnits.FromTwips(value); }

    internal int? GutterWidthTwips { get => RtfNativeUnits.Twips(GutterWidth); set => GutterWidth = RtfNativeUnits.FromTwips(value); }

    internal int? HeaderDistanceTwips { get => RtfNativeUnits.Twips(HeaderDistance); set => HeaderDistance = RtfNativeUnits.FromTwips(value); }

    internal int? FooterDistanceTwips { get => RtfNativeUnits.Twips(FooterDistance); set => FooterDistance = RtfNativeUnits.FromTwips(value); }

    internal int? PageNumberPositionXTwips { get => RtfNativeUnits.Twips(PageNumberPositionX); set => PageNumberPositionX = RtfNativeUnits.FromTwips(value); }

    internal int? PageNumberPositionYTwips { get => RtfNativeUnits.Twips(PageNumberPositionY); set => PageNumberPositionY = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfParagraph {
    internal int? LeftIndentTwips { get => RtfNativeUnits.Twips(IndentStart); set => IndentStart = RtfNativeUnits.FromTwips(value); }

    internal int? RightIndentTwips { get => RtfNativeUnits.Twips(IndentEnd); set => IndentEnd = RtfNativeUnits.FromTwips(value); }

    internal int? FirstLineIndentTwips { get => RtfNativeUnits.Twips(FirstLineIndent); set => FirstLineIndent = RtfNativeUnits.FromTwips(value); }

    internal int? SpaceBeforeTwips { get => RtfNativeUnits.Twips(SpacingBefore); set => SpacingBefore = RtfNativeUnits.FromTwips(value); }

    internal int? SpaceAfterTwips { get => RtfNativeUnits.Twips(SpacingAfter); set => SpacingAfter = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfParagraphFrame {
    internal int? WidthTwips { get => RtfNativeUnits.Twips(Width); set => Width = RtfNativeUnits.FromTwips(value); }

    internal int? HeightTwips { get => RtfNativeUnits.Twips(Height); set => Height = RtfNativeUnits.FromTwips(value); }

    internal int? HorizontalPositionTwips { get => RtfNativeUnits.Twips(HorizontalOffset); set => HorizontalOffset = RtfNativeUnits.FromTwips(value); }

    internal int? VerticalPositionTwips { get => RtfNativeUnits.Twips(VerticalOffset); set => VerticalOffset = RtfNativeUnits.FromTwips(value); }

    internal int? TextWrapDistanceTwips { get => RtfNativeUnits.Twips(TextWrapDistance); set => TextWrapDistance = RtfNativeUnits.FromTwips(value); }

    internal int? TextWrapDistanceHorizontalTwips { get => RtfNativeUnits.Twips(TextWrapDistanceHorizontal); set => TextWrapDistanceHorizontal = RtfNativeUnits.FromTwips(value); }

    internal int? TextWrapDistanceVerticalTwips { get => RtfNativeUnits.Twips(TextWrapDistanceVertical); set => TextWrapDistanceVertical = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfRun {
    internal int? CharacterSpacingTwips { get => RtfNativeUnits.Twips(CharacterSpacing); set => CharacterSpacing = RtfNativeUnits.FromTwips(value); }

    internal int? KerningHalfPoints { get => RtfNativeUnits.HalfPoints(Kerning); set => Kerning = RtfNativeUnits.FromHalfPoints(value); }

    internal int? CharacterOffsetHalfPoints { get => RtfNativeUnits.HalfPoints(CharacterOffset); set => CharacterOffset = RtfNativeUnits.FromHalfPoints(value); }

    internal double? FontSizePoints { get => FontSize?.ToPoints(); set => FontSize = RtfNativeUnits.FromPoints(value); }
}

public sealed partial class RtfSection {
    internal int? ColumnSpaceTwips { get => RtfNativeUnits.Twips(ColumnSpace); set => ColumnSpace = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfSectionColumn {
    internal int? WidthTwips { get => RtfNativeUnits.Twips(Width); set => Width = RtfNativeUnits.FromTwips(value); }

    internal int? SpaceAfterTwips { get => RtfNativeUnits.Twips(SpaceAfter); set => SpaceAfter = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfStyle {
    internal int? LeftIndentTwips { get => RtfNativeUnits.Twips(IndentStart); set => IndentStart = RtfNativeUnits.FromTwips(value); }

    internal int? RightIndentTwips { get => RtfNativeUnits.Twips(IndentEnd); set => IndentEnd = RtfNativeUnits.FromTwips(value); }

    internal int? FirstLineIndentTwips { get => RtfNativeUnits.Twips(FirstLineIndent); set => FirstLineIndent = RtfNativeUnits.FromTwips(value); }

    internal int? SpaceBeforeTwips { get => RtfNativeUnits.Twips(SpacingBefore); set => SpacingBefore = RtfNativeUnits.FromTwips(value); }

    internal int? SpaceAfterTwips { get => RtfNativeUnits.Twips(SpacingAfter); set => SpacingAfter = RtfNativeUnits.FromTwips(value); }

    internal double? FontSizePoints { get => FontSize?.ToPoints(); set => FontSize = RtfNativeUnits.FromPoints(value); }
}

public sealed partial class RtfTableCell {
    internal int? RightBoundaryTwips { get => RtfNativeUnits.Twips(RightBoundary); set => RightBoundary = RtfNativeUnits.FromTwips(value); }

    internal int? PaddingTopTwips { get => RtfNativeUnits.Twips(PaddingTop); set => PaddingTop = RtfNativeUnits.FromTwips(value); }

    internal int? PaddingLeftTwips { get => RtfNativeUnits.Twips(PaddingLeft); set => PaddingLeft = RtfNativeUnits.FromTwips(value); }

    internal int? PaddingBottomTwips { get => RtfNativeUnits.Twips(PaddingBottom); set => PaddingBottom = RtfNativeUnits.FromTwips(value); }

    internal int? PaddingRightTwips { get => RtfNativeUnits.Twips(PaddingRight); set => PaddingRight = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfTableRow {
    internal int? HeightTwips { get => RtfNativeUnits.Twips(Height); set => Height = RtfNativeUnits.FromTwips(value); }

    internal int? CellGapTwips { get => RtfNativeUnits.Twips(CellGap); set => CellGap = RtfNativeUnits.FromTwips(value); }

    internal int? LeftIndentTwips { get => RtfNativeUnits.Twips(LeftIndent); set => LeftIndent = RtfNativeUnits.FromTwips(value); }

    internal int? PaddingTopTwips { get => RtfNativeUnits.Twips(PaddingTop); set => PaddingTop = RtfNativeUnits.FromTwips(value); }

    internal int? PaddingLeftTwips { get => RtfNativeUnits.Twips(PaddingLeft); set => PaddingLeft = RtfNativeUnits.FromTwips(value); }

    internal int? PaddingBottomTwips { get => RtfNativeUnits.Twips(PaddingBottom); set => PaddingBottom = RtfNativeUnits.FromTwips(value); }

    internal int? PaddingRightTwips { get => RtfNativeUnits.Twips(PaddingRight); set => PaddingRight = RtfNativeUnits.FromTwips(value); }

    internal int? SpacingTopTwips { get => RtfNativeUnits.Twips(SpacingTop); set => SpacingTop = RtfNativeUnits.FromTwips(value); }

    internal int? SpacingLeftTwips { get => RtfNativeUnits.Twips(SpacingLeft); set => SpacingLeft = RtfNativeUnits.FromTwips(value); }

    internal int? SpacingBottomTwips { get => RtfNativeUnits.Twips(SpacingBottom); set => SpacingBottom = RtfNativeUnits.FromTwips(value); }

    internal int? SpacingRightTwips { get => RtfNativeUnits.Twips(SpacingRight); set => SpacingRight = RtfNativeUnits.FromTwips(value); }

    internal int? HorizontalPositionTwips { get => RtfNativeUnits.Twips(HorizontalOffset); set => HorizontalOffset = RtfNativeUnits.FromTwips(value); }

    internal int? VerticalPositionTwips { get => RtfNativeUnits.Twips(VerticalOffset); set => VerticalOffset = RtfNativeUnits.FromTwips(value); }

    internal int? TextWrapLeftTwips { get => RtfNativeUnits.Twips(TextWrapLeft); set => TextWrapLeft = RtfNativeUnits.FromTwips(value); }

    internal int? TextWrapRightTwips { get => RtfNativeUnits.Twips(TextWrapRight); set => TextWrapRight = RtfNativeUnits.FromTwips(value); }

    internal int? TextWrapTopTwips { get => RtfNativeUnits.Twips(TextWrapTop); set => TextWrapTop = RtfNativeUnits.FromTwips(value); }

    internal int? TextWrapBottomTwips { get => RtfNativeUnits.Twips(TextWrapBottom); set => TextWrapBottom = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfTableRowBorder {
    internal int? WidthTwips { get => RtfNativeUnits.Twips(Width); set => Width = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfTableCellBorder {
    internal int? WidthTwips { get => RtfNativeUnits.Twips(Width); set => Width = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfCharacterBorder {
    internal int? WidthTwips { get => RtfNativeUnits.Twips(Width); set => Width = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfParagraphBorder {
    internal int? WidthTwips { get => RtfNativeUnits.Twips(Width); set => Width = RtfNativeUnits.FromTwips(value); }

    internal int? SpaceTwips { get => RtfNativeUnits.Twips(Space); set => Space = RtfNativeUnits.FromTwips(value); }
}

public sealed partial class RtfPageBorder {
    internal int? WidthTwips { get => RtfNativeUnits.Twips(Width); set => Width = RtfNativeUnits.FromTwips(value); }

    internal int? SpacePoints { get => RtfNativeUnits.WholePoints(Space); set => Space = RtfNativeUnits.FromWholePoints(value); }
}

public sealed partial class RtfObject {
    internal int? WidthTwips { get => RtfNativeUnits.Twips(Width); set => Width = RtfNativeUnits.FromTwips(value); }

    internal int? HeightTwips { get => RtfNativeUnits.Twips(Height); set => Height = RtfNativeUnits.FromTwips(value); }
}
