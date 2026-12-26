namespace OfficeIMO.Rtf;

internal static partial class RtfSemanticReader {
    private sealed class CharacterState : RtfTextDecodingState {
        public bool UseDefaultCharacterFormatting { get; set; }

        // The separate font, size, bold and italic of right-to-left and complex scripts. The model has one set, so these only feed the loss check.
        public string? AssociatedScript { get; set; }
        public int? ComplexFontId { get; set; }
        public double? ComplexFontSize { get; set; }
        public bool? ComplexBold { get; set; }
        public bool? ComplexItalic { get; set; }
        public bool Bold { get => DirectBold ?? false; set => DirectBold = value; }

        /// <summary>Authored Bold override. Null inherits from the selected style; an explicit default clears that style value.</summary>
        public bool? DirectBold { get; set; }
        public bool Italic { get => DirectItalic ?? false; set => DirectItalic = value; }

        /// <summary>Authored Italic override. Null inherits from the selected style; an explicit default clears that style value.</summary>
        public bool? DirectItalic { get; set; }
        public OfficeTextDecorationStyle UnderlineStyle { get => DirectUnderlineStyle ?? OfficeTextDecorationStyle.None; set => DirectUnderlineStyle = value; }

        /// <summary>Authored UnderlineStyle override. Null inherits from the selected style; an explicit default clears that style value.</summary>
        public OfficeTextDecorationStyle? DirectUnderlineStyle { get; set; }
        public bool Strikethrough { get; set; }
        public bool DoubleStrikethrough { get; set; }
        public bool Hidden { get => DirectHidden ?? false; set => DirectHidden = value; }
        public bool? DirectHidden { get; set; }
        public bool Outline { get; set; }
        public bool Shadow { get; set; }
        public bool Emboss { get; set; }
        public bool Imprint { get; set; }
        public RtfCapsStyle CapsStyle { get; set; } = RtfCapsStyle.None;
        public RtfVerticalPosition VerticalPosition { get; set; } = RtfVerticalPosition.Baseline;
        public double? FontSize { get; set; }
        public int? FontId { get; set; }
        public int? ForegroundColorIndex { get; set; }
        public int? HighlightColorIndex { get; set; }
        public int? CharacterBackgroundColorIndex { get; set; }
        public int? CharacterShadingForegroundColorIndex { get; set; }
        public int? CharacterShadingPatternPercent { get; set; }
        public RtfShadingPattern CharacterShadingPattern { get; set; } = RtfShadingPattern.None;
        public RtfCharacterBorder CharacterBorder { get; } = new RtfCharacterBorder();
        public bool CurrentCharacterBorderActive { get; set; }
        public int? UnderlineColorIndex { get; set; }
        public int? CharacterSpacingTwips { get; set; }
        public int? CharacterScalePercent { get; set; }
        public int? KerningHalfPoints { get; set; }
        public int? CharacterOffsetHalfPoints { get; set; }
        public int? CharacterStyleId { get; set; }
        public RtfTextDirection? Direction { get; set; }
        public int? DefaultLanguageId { get; set; }
        public int? LanguageId { get; set; }
        public RtfRevisionKind RevisionKind { get; set; } = RtfRevisionKind.None;
        public int? RevisionAuthorIndex { get; set; }
        public int? RevisionTimestampValue { get; set; }
        public int? CharacterRevisionSaveId { get; set; }
        public int? InsertionRevisionSaveId { get; set; }
        public int? DeletionRevisionSaveId { get; set; }
        public OfficeAlignment Alignment { get => DirectAlignment ?? OfficeAlignment.Left; set => DirectAlignment = value; }

        /// <summary>Authored Alignment override. Null inherits from the selected style; an explicit default clears that style value.</summary>
        public OfficeAlignment? DirectAlignment { get; set; }
        public RtfTextDirection? ParagraphDirection { get; set; }
        public int? ParagraphStyleId { get; set; }
        public int? ListId { get; set; }
        public int? ListDefinitionId { get; set; }
        public int? ListLevel { get; set; }
        public RtfListKind ListKind { get; set; } = RtfListKind.None;
        public RtfLegacyNumbering LegacyNumbering { get; } = new RtfLegacyNumbering();
        public RtfLegacyNumbering PendingLegacyNumberingAfterReset { get; } = new RtfLegacyNumbering();
        public bool HasPendingLegacyNumberingAfterReset { get; set; }
        public RtfParagraph? ListText { get; set; }
        public RtfParagraph? PendingListTextAfterReset { get; set; }
        public int? LeftIndentTwips { get; set; }
        public int? RightIndentTwips { get; set; }
        public int? FirstLineIndentTwips { get; set; }
        public int? SpaceBeforeTwips { get; set; }
        public int? SpaceAfterTwips { get; set; }
        public bool? SpacingBeforeAuto { get; set; }
        public bool? SpacingAfterAuto { get; set; }
        public int? LineSpacingTwips { get; set; }
        public bool? LineSpacingMultiple { get; set; }
        public int? BackgroundColorIndex { get; set; }
        public int? ShadingForegroundColorIndex { get; set; }
        public int? ShadingPatternPercent { get; set; }
        public RtfShadingPattern ShadingPattern { get; set; } = RtfShadingPattern.None;
        public IReadOnlyList<RtfParagraphBorderSide>? CurrentParagraphBorderSides { get; set; }

        public RtfPageBorderSide? CurrentPageBorderSide { get; set; }
        public RtfParagraphBorder TopBorder { get; } = new RtfParagraphBorder();
        public RtfParagraphBorder LeftBorder { get; } = new RtfParagraphBorder();
        public RtfParagraphBorder BottomBorder { get; } = new RtfParagraphBorder();
        public RtfParagraphBorder RightBorder { get; } = new RtfParagraphBorder();
        public RtfParagraphBorder BetweenBorder { get; } = new RtfParagraphBorder();
        public bool PageBreakBefore { get => DirectPageBreakBefore ?? false; set => DirectPageBreakBefore = value; }

        /// <summary>Authored PageBreakBefore override. Null inherits from the selected style; an explicit default clears that style value.</summary>
        public bool? DirectPageBreakBefore { get; set; }
        public bool KeepWithNext { get => DirectKeepWithNext ?? false; set => DirectKeepWithNext = value; }

        /// <summary>Authored KeepWithNext override. Null inherits from the selected style; an explicit default clears that style value.</summary>
        public bool? DirectKeepWithNext { get; set; }
        public bool KeepLinesTogether { get => DirectKeepLinesTogether ?? false; set => DirectKeepLinesTogether = value; }

        /// <summary>Authored KeepLinesTogether override. Null inherits from the selected style; an explicit default clears that style value.</summary>
        public bool? DirectKeepLinesTogether { get; set; }
        public bool SuppressLineNumbers { get => DirectSuppressLineNumbers ?? false; set => DirectSuppressLineNumbers = value; }

        /// <summary>Authored SuppressLineNumbers override. Null inherits from the selected style; an explicit default clears that style value.</summary>
        public bool? DirectSuppressLineNumbers { get; set; }
        public bool? AutoHyphenation { get; set; }
        public bool? ContextualSpacing { get; set; }
        public bool? AdjustRightIndent { get; set; }
        public bool? SnapToLineGrid { get; set; }
        public bool? WidowControl { get; set; }
        public int? OutlineLevel { get; set; }
        public int? ParagraphRevisionSaveId { get; set; }
        public RtfParagraphFrame Frame { get; } = new RtfParagraphFrame();
        public List<RtfTabStop> TabStops { get; } = new List<RtfTabStop>();
        public RtfTabAlignment PendingTabAlignment { get; set; } = RtfTabAlignment.Left;
        public RtfTabLeader PendingTabLeader { get; set; } = RtfTabLeader.None;
        public int DocumentAnsiCodePage { get; set; } = RtfAnsiCodePage.DefaultWindowsCodePage;
        public bool HasExplicitAnsiCodePage { get; set; }

        public CharacterState Clone() {
            var clone = new CharacterState {
                AssociatedScript = AssociatedScript,
                ComplexFontId = ComplexFontId,
                ComplexFontSize = ComplexFontSize,
                ComplexBold = ComplexBold,
                ComplexItalic = ComplexItalic,
                UseDefaultCharacterFormatting = UseDefaultCharacterFormatting,
                DirectBold = DirectBold,
                DirectItalic = DirectItalic,
                DirectUnderlineStyle = DirectUnderlineStyle,
                Strikethrough = Strikethrough,
                DoubleStrikethrough = DoubleStrikethrough,
                DirectHidden = DirectHidden,
                Outline = Outline,
                Shadow = Shadow,
                Emboss = Emboss,
                Imprint = Imprint,
                CapsStyle = CapsStyle,
                VerticalPosition = VerticalPosition,
                FontSize = FontSize,
                FontId = FontId,
                ForegroundColorIndex = ForegroundColorIndex,
                HighlightColorIndex = HighlightColorIndex,
                CharacterBackgroundColorIndex = CharacterBackgroundColorIndex,
                CharacterShadingForegroundColorIndex = CharacterShadingForegroundColorIndex,
                CharacterShadingPatternPercent = CharacterShadingPatternPercent,
                CharacterShadingPattern = CharacterShadingPattern,
                CurrentCharacterBorderActive = CurrentCharacterBorderActive,
                UnderlineColorIndex = UnderlineColorIndex,
                CharacterSpacingTwips = CharacterSpacingTwips,
                CharacterScalePercent = CharacterScalePercent,
                KerningHalfPoints = KerningHalfPoints,
                CharacterOffsetHalfPoints = CharacterOffsetHalfPoints,
                CharacterStyleId = CharacterStyleId,
                Direction = Direction,
                DefaultLanguageId = DefaultLanguageId,
                LanguageId = LanguageId,
                RevisionKind = RevisionKind,
                RevisionAuthorIndex = RevisionAuthorIndex,
                RevisionTimestampValue = RevisionTimestampValue,
                CharacterRevisionSaveId = CharacterRevisionSaveId,
                InsertionRevisionSaveId = InsertionRevisionSaveId,
                DeletionRevisionSaveId = DeletionRevisionSaveId,
                DirectAlignment = DirectAlignment,
                ParagraphDirection = ParagraphDirection,
                ParagraphStyleId = ParagraphStyleId,
                ListId = ListId,
                ListDefinitionId = ListDefinitionId,
                ListLevel = ListLevel,
                ListKind = ListKind,
                HasPendingLegacyNumberingAfterReset = HasPendingLegacyNumberingAfterReset,
                ListText = ListText,
                PendingListTextAfterReset = PendingListTextAfterReset,
                LeftIndentTwips = LeftIndentTwips,
                RightIndentTwips = RightIndentTwips,
                FirstLineIndentTwips = FirstLineIndentTwips,
                SpaceBeforeTwips = SpaceBeforeTwips,
                SpaceAfterTwips = SpaceAfterTwips,
                SpacingBeforeAuto = SpacingBeforeAuto,
                SpacingAfterAuto = SpacingAfterAuto,
                LineSpacingTwips = LineSpacingTwips,
                LineSpacingMultiple = LineSpacingMultiple,
                BackgroundColorIndex = BackgroundColorIndex,
                ShadingForegroundColorIndex = ShadingForegroundColorIndex,
                ShadingPatternPercent = ShadingPatternPercent,
                ShadingPattern = ShadingPattern,
                CurrentParagraphBorderSides = CurrentParagraphBorderSides,
                CurrentPageBorderSide = CurrentPageBorderSide,
                DirectPageBreakBefore = DirectPageBreakBefore,
                DirectKeepWithNext = DirectKeepWithNext,
                DirectKeepLinesTogether = DirectKeepLinesTogether,
                DirectSuppressLineNumbers = DirectSuppressLineNumbers,
                AutoHyphenation = AutoHyphenation,
                ContextualSpacing = ContextualSpacing,
                AdjustRightIndent = AdjustRightIndent,
                SnapToLineGrid = SnapToLineGrid,
                WidowControl = WidowControl,
                OutlineLevel = OutlineLevel,
                ParagraphRevisionSaveId = ParagraphRevisionSaveId,
                PendingTabAlignment = PendingTabAlignment,
                PendingTabLeader = PendingTabLeader,
                AnsiCodePage = AnsiCodePage,
                DocumentAnsiCodePage = DocumentAnsiCodePage,
                HasExplicitAnsiCodePage = HasExplicitAnsiCodePage,
                UnicodeSkipCount = UnicodeSkipCount,
                SkipCharacters = SkipCharacters,
                PendingHighSurrogate = PendingHighSurrogate,
                PendingAnsiLeadByte = PendingAnsiLeadByte
            };
            clone.CharacterBorder.CopyFrom(CharacterBorder);
            clone.LegacyNumbering.CopyFrom(LegacyNumbering);
            clone.PendingLegacyNumberingAfterReset.CopyFrom(PendingLegacyNumberingAfterReset);
            clone.Frame.CopyFrom(Frame);
            foreach (RtfTabStop tabStop in TabStops) {
                clone.TabStops.Add(new RtfTabStop(tabStop.Position, tabStop.Alignment, tabStop.Leader));
            }

            CopyBorder(TopBorder, clone.TopBorder);
            CopyBorder(LeftBorder, clone.LeftBorder);
            CopyBorder(BottomBorder, clone.BottomBorder);
            CopyBorder(RightBorder, clone.RightBorder);
            CopyBorder(BetweenBorder, clone.BetweenBorder);
            return clone;
        }

        public void ResetCharacter() {
            AssociatedScript = null;
            ComplexFontId = null;
            ComplexFontSize = null;
            ComplexBold = null;
            ComplexItalic = null;
            UseDefaultCharacterFormatting = true;
            Bold = false;
            Italic = false;
            UnderlineStyle = OfficeTextDecorationStyle.None;
            Strikethrough = false;
            DoubleStrikethrough = false;
            Hidden = false;
            Outline = false;
            Shadow = false;
            Emboss = false;
            Imprint = false;
            CapsStyle = RtfCapsStyle.None;
            VerticalPosition = RtfVerticalPosition.Baseline;
            FontSize = null;
            FontId = null;
            ForegroundColorIndex = null;
            HighlightColorIndex = null;
            CharacterBackgroundColorIndex = null;
            CharacterShadingForegroundColorIndex = null;
            CharacterShadingPatternPercent = null;
            CharacterShadingPattern = RtfShadingPattern.None;
            CharacterBorder.Clear();
            CurrentCharacterBorderActive = false;
            UnderlineColorIndex = null;
            CharacterSpacingTwips = null;
            CharacterScalePercent = null;
            KerningHalfPoints = null;
            CharacterOffsetHalfPoints = null;
            CharacterStyleId = null;
            Direction = null;
            LanguageId = DefaultLanguageId;
            RevisionKind = RtfRevisionKind.None;
            RevisionAuthorIndex = null;
            RevisionTimestampValue = null;
            CharacterRevisionSaveId = null;
            InsertionRevisionSaveId = null;
            DeletionRevisionSaveId = null;
        }

        public void ResetParagraph() {
            DirectAlignment = null;
            ParagraphDirection = null;
            ParagraphStyleId = null;
            ListId = null;
            ListDefinitionId = null;
            ListLevel = null;
            ListKind = RtfListKind.None;
            LegacyNumbering.Clear();
            PendingLegacyNumberingAfterReset.Clear();
            HasPendingLegacyNumberingAfterReset = false;
            ListText = null;
            PendingListTextAfterReset = null;
            LeftIndentTwips = null;
            RightIndentTwips = null;
            FirstLineIndentTwips = null;
            SpaceBeforeTwips = null;
            SpaceAfterTwips = null;
            SpacingBeforeAuto = null;
            SpacingAfterAuto = null;
            LineSpacingTwips = null;
            LineSpacingMultiple = null;
            BackgroundColorIndex = null;
            ShadingForegroundColorIndex = null;
            ShadingPatternPercent = null;
            ShadingPattern = RtfShadingPattern.None;
            CurrentParagraphBorderSides = null;
            CurrentPageBorderSide = null;
            ClearBorder(TopBorder);
            ClearBorder(LeftBorder);
            ClearBorder(BottomBorder);
            ClearBorder(RightBorder);
            ClearBorder(BetweenBorder);
            DirectPageBreakBefore = null;
            DirectKeepWithNext = null;
            DirectKeepLinesTogether = null;
            DirectSuppressLineNumbers = null;
            AutoHyphenation = null;
            ContextualSpacing = null;
            AdjustRightIndent = null;
            SnapToLineGrid = null;
            WidowControl = null;
            OutlineLevel = null;
            ParagraphRevisionSaveId = null;
            Frame.Clear();
            TabStops.Clear();
            PendingTabAlignment = RtfTabAlignment.Left;
            PendingTabLeader = RtfTabLeader.None;
        }

        public void AddTabStop(int positionTwips, RtfTabAlignment alignment) {
            TabStops.Add(new RtfTabStop(RtfNativeUnits.FromTwips(positionTwips), alignment, PendingTabLeader));
            PendingTabAlignment = RtfTabAlignment.Left;
            PendingTabLeader = RtfTabLeader.None;
        }

        public RtfParagraphBorder GetParagraphBorder(RtfParagraphBorderSide side) {
            switch (side) {
                case RtfParagraphBorderSide.Top:
                    return TopBorder;
                case RtfParagraphBorderSide.Left:
                    return LeftBorder;
                case RtfParagraphBorderSide.Bottom:
                    return BottomBorder;
                case RtfParagraphBorderSide.Between:
                    return BetweenBorder;
                default:
                    return RightBorder;
            }
        }

        /// <summary>Applies one border control to the side it follows, or to all four after a box control.</summary>
        public bool UpdateCurrentParagraphBorders(Action<RtfParagraphBorder> update) {
            if (CurrentParagraphBorderSides == null) return false;
            foreach (RtfParagraphBorderSide side in CurrentParagraphBorderSides) update(GetParagraphBorder(side));
            return true;
        }

        private static void CopyBorder(RtfParagraphBorder source, RtfParagraphBorder destination) {
            destination.DirectStyle = source.DirectStyle;
            destination.Width = source.Width;
            destination.Space = source.Space;
            destination.ColorIndex = source.ColorIndex;
        }

        private static void ClearBorder(RtfParagraphBorder border) {
            border.DirectStyle = null;
            border.Width = null;
            border.Space = null;
            border.ColorIndex = null;
        }
    }
}
