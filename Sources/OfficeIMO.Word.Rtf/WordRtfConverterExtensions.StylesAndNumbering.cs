using System.Globalization;
using OfficeIMO.Rtf.Writing;
using OfficeIMO.Word.LegacyDoc.Model;

namespace OfficeIMO.Word.Rtf;

public static partial class WordRtfConverterExtensions {
    private const int MaximumWordListLevel = 8;

    private static void CopyWordStylesAndNumbering(WordDocument source, RtfDocument destination) {
        OfficeXmlNode styles = source.StylesNode();
        if (styles.Exists) {
            OfficeXmlNode[] definitions = styles.ModelChildren("style").Where(style => style.WAttr("styleId") != null).ToArray();
            string? defaultParagraphId = definitions.LastOrDefault(style =>
                (style.WAttr("type") ?? "paragraph") == "paragraph" && WordXml.ParseOnOff(style.WAttr("default")) == true).WAttr("styleId");
            var ids = new Dictionary<string, int>(StringComparer.Ordinal);
            // RTF style zero is the implicit paragraph default, regardless of the Word catalogue's order.
            if (defaultParagraphId != null) ids[defaultParagraphId] = 0;
            int nextId = 1;
            foreach (OfficeXmlNode style in definitions) {
                string id = style.WAttr("styleId")!;
                if (!ids.ContainsKey(id)) ids[id] = nextId++;
            }

            foreach (OfficeXmlNode style in definitions) {
                string styleId = style.WAttr("styleId")!;
                RtfStyleKind kind = ToRtfStyleKind(style.WAttr("type"));
                // The name is what Word matches its built-in styles by, so "heading 1" stays a heading in the RTF file.
                RtfStyle target = destination.AddStyle(ids[styleId], style.ChildVal("name") ?? styleId, kind);
                target.SourceId = styleId;
                target.BasedOnStyleId = ResolveStyleReference(style.ChildVal("basedOn"), ids);
                target.NextStyleId = ResolveStyleReference(style.ChildVal("next"), ids);
                target.LinkedStyleId = ResolveStyleReference(style.ChildVal("link"), ids);
                target.AutoUpdate = style.ModelChild("autoRedefine").Exists;
                target.Hidden = style.ModelChild("hidden").Exists;
                target.Locked = style.ModelChild("locked").Exists;
                target.SemiHidden = style.ModelChild("semiHidden").Exists;
                target.UnhideWhenUsed = style.ModelChild("unhideWhenUsed").Exists;
                target.QuickFormat = style.ModelChild("qFormat").Exists;
                target.Priority = WordXml.ParseInt32(style.ChildVal("uiPriority"));
                CopyWordStyleFormatting(style, target, source, destination);
            }
            CopyWordDocumentDefaults(source, styles.ModelChild("docDefaults"), destination);
        }

        CopyWordNumbering(source, destination);
    }

    private static void CopyWordStyleFormatting(OfficeXmlNode source, RtfStyle destination, WordDocument word, RtfDocument document) {
        CopyWordStyleRunFormatting(source.ModelChild("rPr"), destination, word, document);
        CopyWordStyleParagraphFormatting(source.ModelChild("pPr"), destination, word, document);
        if (destination.Kind == RtfStyleKind.Paragraph && source.ModelChild("pPr").ModelChild("tabs").Exists) {
            destination.ReplaceTabStops(ReadEffectiveTabStops(StyleProperties(word, source.WAttr("styleId"), "paragraph", "pPr")));
        }
    }

    // RTF has no document defaults, so they become part of the styles that are based on nothing.
    private static void CopyWordDocumentDefaults(WordDocument source, OfficeXmlNode defaults, RtfDocument destination) {
        OfficeXmlNode run = defaults.ModelChild("rPrDefault").ModelChild("rPr");
        OfficeXmlNode paragraph = defaults.ModelChild("pPrDefault").ModelChild("pPr");
        if (!run.HasChildren() && !paragraph.HasChildren()) return;
        if (!destination.Styles.Any(style => style.Id == 0 && style.Kind == RtfStyleKind.Paragraph)) destination.AddStyle(0, "Normal");
        var values = new RtfStyle(0, "Defaults");
        CopyWordStyleRunFormatting(run, values, source, destination);
        CopyWordStyleParagraphFormatting(paragraph, values, source, destination);
        foreach (RtfStyle style in destination.Styles) {
            if (style.Kind != RtfStyleKind.Paragraph || style.BasedOnStyleId.HasValue) continue;
            style.Bold ??= values.Bold;
            style.Italic ??= values.Italic;
            style.FontSize ??= values.FontSize;
            style.FontId ??= values.FontId;
            style.ForegroundColorIndex ??= values.ForegroundColorIndex;
            style.Alignment ??= values.Alignment;
            style.LeftIndentTwips ??= values.LeftIndentTwips;
            style.RightIndentTwips ??= values.RightIndentTwips;
            style.FirstLineIndentTwips ??= values.FirstLineIndentTwips;
            style.SpaceBeforeTwips ??= values.SpaceBeforeTwips;
            style.SpaceAfterTwips ??= values.SpaceAfterTwips;
            if (!style.LineSpacingTwips.HasValue) {
                style.LineSpacingTwips = values.LineSpacingTwips;
                style.LineSpacingMultiple = values.LineSpacingMultiple;
            }
            style.ContextualSpacing ??= values.ContextualSpacing;
            style.WidowControl ??= values.WidowControl;
            style.KeepWithNext ??= values.KeepWithNext;
            style.KeepLinesTogether ??= values.KeepLinesTogether;
        }
    }

    private static void CopyWordStyleRunFormatting(OfficeXmlNode run, RtfStyle destination, WordDocument word, RtfDocument document) {
        if (run.Exists) {
            destination.Bold = ReadToggle(run.ModelChild("b"));
            destination.Italic = ReadToggle(run.ModelChild("i"));
            destination.TextHidden = ReadToggle(run.ModelChild("vanish"));
            if (ParseUnderlineToken(run.ChildVal("u")) is WordUnderlineStyle underline) destination.UnderlineStyle = ToRtfUnderlineStyle(underline);
            if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(run.ChildVal("sz"), NumberStyles.Float, CultureInfo.InvariantCulture, out double halfPoints)) destination.FontSizePoints = halfPoints / 2d;
            string? font = WordEffectiveFormatting.ResolveFontFamily(new[] { run }, word) ?? run.ModelChild("rFonts").WAttr("eastAsia");
            if (!string.IsNullOrWhiteSpace(font)) destination.FontId = document.AddFont(font!);
            string? color = WordRunFormatting.ResolveColorHex(run.ModelChild("color"), word);
            if (string.Equals(color, "auto", StringComparison.OrdinalIgnoreCase)) destination.ForegroundColorIndex = 0;
            else if (color != null && TryParseHexColor(color, out byte red, out byte green, out byte blue)) destination.ForegroundColorIndex = GetOrAddColor(document, red, green, blue);
            OfficeXmlNode characterShading = run.ModelChild("shd");
            string? fill = WordRunFormatting.ResolveShadingBackgroundColorHex(characterShading, word) ?? characterShading.WAttr("fill");
            string? pattern = characterShading.WVal();
            if (pattern == "clear" || pattern == "solid") {
                if (string.Equals(fill, "auto", StringComparison.OrdinalIgnoreCase)) destination.HighlightColorIndex = 0;
                else if (fill != null && TryParseHexColor(fill, out byte fillRed, out byte fillGreen, out byte fillBlue)) destination.HighlightColorIndex = GetOrAddColor(document, fillRed, fillGreen, fillBlue);
            }
        }
    }

    private static void CopyWordStyleParagraphFormatting(OfficeXmlNode paragraph, RtfStyle destination, WordDocument word, RtfDocument document) {
        if (paragraph.IsNone) return;
        destination.Alignment = ToRtfTextAlignment(paragraph.ChildVal("jc"));
        destination.ParagraphDirection = ReadParagraphDirection(paragraph);
        OfficeXmlNode numberingProperties = paragraph.ModelChild("numPr");
        destination.ListId = WordXml.ParseInt32(numberingProperties.ChildVal("numId"));
        destination.ListLevel = WordXml.ParseInt32(numberingProperties.ChildVal("ilvl"));
        OfficeXmlNode indentation = paragraph.ModelChild("ind");
        destination.LeftIndentTwips = ParseInt(indentation.WAttr("left") ?? indentation.WAttr("start"));
        destination.RightIndentTwips = ParseInt(indentation.WAttr("right") ?? indentation.WAttr("end"));
        destination.FirstLineIndentTwips = ParseInt(indentation.WAttr("firstLine")) ?? Negate(ParseInt(indentation.WAttr("hanging")));
        OfficeXmlNode spacing = paragraph.ModelChild("spacing");
        destination.SpaceBeforeTwips = ParseInt(spacing.WAttr("before"));
        destination.SpaceAfterTwips = ParseInt(spacing.WAttr("after"));
        int? lineSpacing = ParseInt(spacing.WAttr("line"));
        string? lineSpacingRule = spacing.WAttr("lineRule");
        destination.LineSpacingTwips = ToRtfLineSpacingValue(lineSpacing, lineSpacingRule);
        destination.LineSpacingMultiple = ToRtfLineSpacingMultiple(lineSpacing, lineSpacingRule);
        destination.SpacingBeforeAuto = WordXml.ParseOnOff(spacing.WAttr("beforeAutospacing"));
        destination.SpacingAfterAuto = WordXml.ParseOnOff(spacing.WAttr("afterAutospacing"));
        destination.ContextualSpacing = ReadToggle(paragraph.ModelChild("contextualSpacing"));
        destination.WidowControl = ReadToggle(paragraph.ModelChild("widowControl"));
        destination.SuppressLineNumbers = ReadToggle(paragraph.ModelChild("suppressLineNumbers"));
        destination.AutoHyphenation = paragraph.ModelChild("suppressAutoHyphens").IsNone ? null : !paragraph.ModelChild("suppressAutoHyphens").IsOn();
        OfficeXmlNode shading = paragraph.ModelChild("shd");
        if (WordRunFormatting.ResolveShadingFillColorHex(shading, word) is { } background && TryGetColorIndex(document, background, out int backgroundIndex)) {
            destination.BackgroundColorIndex = backgroundIndex;
        }
        OfficeXmlNode borders = paragraph.ModelChild("pBdr");
        CopyWordBorder(borders.ModelChild("top"), destination.TopBorder, word, document);
        CopyWordBorder(borders.ModelChild("left"), destination.LeftBorder, word, document);
        CopyWordBorder(borders.ModelChild("bottom"), destination.BottomBorder, word, document);
        CopyWordBorder(borders.ModelChild("right"), destination.RightBorder, word, document);
        CopyWordBorder(borders.ModelChild("between"), destination.BetweenBorder, word, document);
        CopyParagraphFrame(StyleProperties(word, paragraph.Parent.WAttr("styleId"), "paragraph", "pPr"), destination.Frame);
        destination.PageBreakBefore = ReadToggle(paragraph.ModelChild("pageBreakBefore"));
        destination.KeepWithNext = ReadToggle(paragraph.ModelChild("keepNext"));
        destination.KeepLinesTogether = ReadToggle(paragraph.ModelChild("keepLines"));
        destination.OutlineLevel = WordXml.ParseInt32(paragraph.ChildVal("outlineLvl"));
    }

    private static void CopyWordBorder(OfficeXmlNode source, RtfParagraphBorder target, WordDocument word, RtfDocument document) {
        if (source.IsNone) return;
        target.DirectStyle = ToRtfBorderStyle(source.WVal());
        target.WidthTwips = ReadBorderWidth(source);
        if (WordXml.ParseUInt32(source.WAttr("space")) is uint space) target.Space = OfficeLength.Points(space);
        target.ColorIndex = ReadBorderColor(source, word, document);
    }

    private static void CopyWordNumbering(WordDocument source, RtfDocument destination) {
        OfficeXmlNode numbering = source.NumberingNode();
        if (numbering.IsNone) return;
        IReadOnlyDictionary<int, (RtfImage Picture, int Index)> pictures = ReadWordPictureBullets(source);
        foreach (OfficeXmlNode abstractNum in numbering.ModelChildren("abstractNum")) {
            int? id = WordXml.ParseInt32(abstractNum.WAttr("abstractNumId"));
            if (!id.HasValue) continue;
            RtfListDefinition definition = destination.AddListDefinition(id.Value);
            var seenLevels = new HashSet<int>();
            foreach (OfficeXmlNode wordLevel in abstractNum.ModelChildren("lvl").OrderBy(level => WordXml.ParseInt32(level.WAttr("ilvl")) ?? 0)) {
                int levelIndex = WordXml.ParseInt32(wordLevel.WAttr("ilvl")) ?? definition.Levels.Count;
                ValidateWordListLevel(levelIndex);
                if (!seenLevels.Add(levelIndex)) {
                    throw new InvalidDataException($"Word numbering definition {id.Value} contains duplicate level {levelIndex}.");
                }
                while (definition.Levels.Count < levelIndex) {
                    definition.AddLevel();
                }
                definition.AddParsedLevel(ReadWordListLevel(wordLevel, levelIndex, source, destination, pictures));
            }
        }

        foreach (OfficeXmlNode instance in numbering.ModelChildren("num")) {
            int? id = WordXml.ParseInt32(instance.WAttr("numId"));
            int? abstractId = WordXml.ParseInt32(instance.ChildVal("abstractNumId"));
            if (!id.HasValue || !abstractId.HasValue) continue;
            RtfListOverride item = destination.AddListOverride(id.Value, abstractId.Value);
            int overrideIndex = 0;
            foreach (OfficeXmlNode wordOverride in instance.ModelChildren("lvlOverride")) {
                int effectiveLevelIndex = WordXml.ParseInt32(wordOverride.WAttr("ilvl")) ?? overrideIndex;
                ValidateWordListLevel(effectiveLevelIndex);
                RtfListLevelOverride levelOverride = item.AddLevelOverride();
                levelOverride.LevelIndex = effectiveLevelIndex;
                levelOverride.StartAt = WordXml.ParseInt32(wordOverride.ChildVal("startOverride"));
                levelOverride.OverrideStartAt = levelOverride.StartAt.HasValue;
                OfficeXmlNode overrideLevel = wordOverride.ModelChild("lvl");
                if (overrideLevel.Exists) {
                    levelOverride.OverrideFormat = true;
                    levelOverride.Formatting = ReadWordListLevel(overrideLevel, effectiveLevelIndex, source, destination, pictures);
                }
                overrideIndex++;
            }
        }
    }

    private static RtfListLevel ReadWordListLevel(OfficeXmlNode source, int index, WordDocument word, RtfDocument document, IReadOnlyDictionary<int, (RtfImage Picture, int Index)> pictures) {
        string? format = source.ChildVal("numFmt");
        OfficeXmlNode indentation = source.ModelChild("pPr").ModelChild("ind");
        var level = new RtfListLevel(index, format == "bullet" ? RtfListKind.Bullet : RtfListKind.Decimal) {
            NumberFormat = ToRtfNumberFormat(format),
            StartAt = WordXml.ParseInt32(source.ChildVal("start")),
            Text = source.ChildVal("lvlText"),
            LeftIndentTwips = ParseInt(indentation.WAttr("left") ?? indentation.WAttr("start")),
            FirstLineIndentTwips = ParseInt(indentation.WAttr("firstLine"))
                ?? Negate(ParseInt(indentation.WAttr("hanging"))),
            Alignment = ToRtfListAlignment(WordListLevel.ReadLevelJustification(source.ModelChild("lvlJc").WVal())),
            FollowCharacter = ToRtfFollowCharacter(source.ChildVal("suff")),
            NoRestart = WordXml.ParseInt32(source.ChildVal("lvlRestart")) == 0 ? true : (bool?)null,
            LegalNumbering = ReadToggle(source.ModelChild("isLgl"))
        };
        if (WordXml.ParseInt32(source.ChildVal("lvlPicBulletId")) is int pictureId && pictures.TryGetValue(pictureId, out (RtfImage Picture, int Index) picture)) {
            level.Picture = picture.Picture;
            level.PictureIndex = picture.Index;
        }
        OfficeXmlNode marker = source.ModelChild("rPr");
        if (marker.IsNone) return level;
        var formatting = new RtfStyle(0, "Marker", RtfStyleKind.Character);
        CopyWordStyleRunFormatting(marker, formatting, word, document);
        level.MarkerFormat.FontId = formatting.FontId;
        level.MarkerFormat.FontSize = formatting.FontSize;
        level.MarkerFormat.ForegroundColorIndex = formatting.ForegroundColorIndex;
        level.MarkerFormat.DirectBold = formatting.Bold;
        level.MarkerFormat.DirectItalic = formatting.Italic;
        level.MarkerFormat.DirectUnderlineStyle = formatting.UnderlineStyle;
        if (marker.ModelChild("dstrike") is { Exists: true } doubleStrike && doubleStrike.IsOn()) level.MarkerFormat.StrikethroughStyle = OfficeTextDecorationStyle.Double;
        else if (marker.ModelChild("strike") is { Exists: true } strike && strike.IsOn()) level.MarkerFormat.StrikethroughStyle = OfficeTextDecorationStyle.Single;
        if (marker.ModelChild("caps") is { Exists: true } caps && caps.IsOn()) level.MarkerFormat.CapsStyle = RtfCapsStyle.Caps;
        else if (marker.ModelChild("smallCaps") is { Exists: true } smallCaps && smallCaps.IsOn()) level.MarkerFormat.CapsStyle = RtfCapsStyle.SmallCaps;
        return level;
    }

    /// <summary>A new <c>w:lvl</c> made for <paramref name="container"/> (a <c>w:abstractNum</c> or <c>w:lvlOverride</c>), not yet inserted.</summary>
    private static OfficeXmlNode CreateWordListLevel(OfficeXmlNode container, RtfListLevel source, RtfDocument document, WordPictureBullets? pictures = null) {
        OfficeXmlNode level = container.CreateElement(WordXml.W, "lvl");
        level.SetAttribute(WordXml.W, "ilvl", FormatInt(source.LevelIndex));
        AppendValueChild(level, "start", FormatInt(source.StartAt ?? 1)!);
        AppendValueChild(level, "numFmt", ToWordNumberFormat(source));
        if (source.NoRestart == true) AppendValueChild(level, "lvlRestart", "0");
        if (source.LegalNumbering.HasValue) AppendValueChild(level, "isLgl", FormatOnOff(source.LegalNumbering.Value));
        if (source.FollowCharacter.HasValue) AppendValueChild(level, "suff", ToWordFollowCharacter(source.FollowCharacter.Value));
        AppendValueChild(level, "lvlText", source.Text ?? DefaultLevelText(source));
        if (pictures?.GetId(source) is int pictureId) AppendValueChild(level, "lvlPicBulletId", FormatInt(pictureId)!);
        if (source.Alignment.HasValue) AppendValueChild(level, "lvlJc", ToWordListAlignment(source.Alignment.Value));
        if (source.LeftIndentTwips.HasValue || source.FirstLineIndentTwips.HasValue) {
            OfficeXmlNode properties = level.CreateElement(WordXml.W, "pPr");
            OfficeXmlNode indentation = properties.CreateElement(WordXml.W, "ind");
            indentation.SetAttribute(WordXml.W, "left", FormatInt(source.LeftIndentTwips));
            indentation.SetAttribute(WordXml.W, "hanging", source.FirstLineIndentTwips < 0 ? FormatInt(-source.FirstLineIndentTwips) : null);
            indentation.SetAttribute(WordXml.W, "firstLine", source.FirstLineIndentTwips >= 0 ? FormatInt(source.FirstLineIndentTwips) : null);
            properties.Append(indentation);
            level.Append(properties);
        }
        OfficeXmlNode marker = level.CreateElement(WordXml.W, "rPr");
        RtfRun format = source.MarkerFormat;
        WriteRunProperties(marker, document, format.DirectBold, format.DirectItalic, format.DirectUnderlineStyle, format.FontSize, format.FontId, format.ForegroundColorIndex);
        if (format.StrikethroughStyle != OfficeTextDecorationStyle.None) marker.AddOrdered(WordXml.W, format.StrikethroughStyle == OfficeTextDecorationStyle.Double ? "dstrike" : "strike", WRPrView.Order);
        if (format.CapsStyle != RtfCapsStyle.None) marker.AddOrdered(WordXml.W, format.CapsStyle == RtfCapsStyle.Caps ? "caps" : "smallCaps", WRPrView.Order);
        if (marker.HasChildren()) level.Append(marker);
        return level;
    }

    private static void ApplyRtfStylesAndNumbering(RtfDocument source, WordDocument destination) {
        OfficeXmlNode styles = destination.GetOrAddStylesNode();
        if (styles.IsNone) return;
        var stylesById = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
        foreach (OfficeXmlNode existingStyle in styles.ModelChildren("style").ToList()) {
            string? existingId = existingStyle.WAttr("styleId");
            if (!string.IsNullOrEmpty(existingId)) stylesById[existingId!] = existingStyle;
        }
        foreach (RtfStyle style in source.Styles) {
            string wordStyleId = GetWordStyleId(style.Id, style.Kind);
            if (stylesById.TryGetValue(wordStyleId, out OfficeXmlNode existing)) existing.Remove();
            OfficeXmlNode converted = styles.Append(CreateWordStyle(styles, style, source));
            stylesById[wordStyleId] = converted;
        }

        ApplyRtfNumbering(source, destination);
    }

    private static OfficeXmlNode CreateWordStyle(OfficeXmlNode styles, RtfStyle source, RtfDocument document) {
        OfficeXmlNode style = styles.CreateElement(WordXml.W, "style");
        style.SetAttribute(WordXml.W, "type", ToWordStyleKind(source.Kind));
        style.SetAttribute(WordXml.W, "styleId", GetWordStyleId(source.Id, source.Kind));
        style.AddOrdered(WordXml.W, "name", WordXml.StyleOrder).SetAttribute(WordXml.W, "val", source.Name);
        if (source.BasedOnStyleId.HasValue) style.AddOrdered(WordXml.W, "basedOn", WordXml.StyleOrder).SetAttribute(WordXml.W, "val", GetWordStyleId(source.BasedOnStyleId.Value, source.Kind));
        if (source.NextStyleId.HasValue) style.AddOrdered(WordXml.W, "next", WordXml.StyleOrder).SetAttribute(WordXml.W, "val", GetWordStyleId(source.NextStyleId.Value, RtfStyleKind.Paragraph));
        if (source.LinkedStyleId.HasValue) style.AddOrdered(WordXml.W, "link", WordXml.StyleOrder).SetAttribute(WordXml.W, "val", GetWordStyleId(source.LinkedStyleId.Value, source.Kind == RtfStyleKind.Paragraph ? RtfStyleKind.Character : RtfStyleKind.Paragraph));
        if (source.AutoUpdate) style.AddOrdered(WordXml.W, "autoRedefine", WordXml.StyleOrder);
        if (source.Hidden) style.AddOrdered(WordXml.W, "hidden", WordXml.StyleOrder);
        if (source.Locked) style.AddOrdered(WordXml.W, "locked", WordXml.StyleOrder);
        if (source.SemiHidden) style.AddOrdered(WordXml.W, "semiHidden", WordXml.StyleOrder);
        if (source.UnhideWhenUsed) style.AddOrdered(WordXml.W, "unhideWhenUsed", WordXml.StyleOrder);
        if (source.QuickFormat) style.AddOrdered(WordXml.W, "qFormat", WordXml.StyleOrder);
        if (source.Priority.HasValue) style.AddOrdered(WordXml.W, "uiPriority", WordXml.StyleOrder).SetAttribute(WordXml.W, "val", FormatInt(source.Priority.Value));

        OfficeXmlNode run = style.CreateElement(WordXml.W, "rPr");
        WriteRunProperties(run, document, source.Bold, source.Italic, source.UnderlineStyle, source.FontSize, source.FontId, source.ForegroundColorIndex);
        if (source.TextHidden.HasValue) run.AddOrdered(WordXml.W, "vanish", WRPrView.Order).SetAttribute(WordXml.W, "val", FormatOnOff(source.TextHidden.Value));
        if (source.HighlightColorIndex.HasValue) {
            string? fill = GetColorHex(document, source.HighlightColorIndex.Value);
            if (fill != null || source.HighlightColorIndex == 0) {
                OfficeXmlNode shading = run.AddOrdered(WordXml.W, "shd", WRPrView.Order);
                shading.SetAttribute(WordXml.W, "val", "clear");
                shading.SetAttribute(WordXml.W, "fill", fill ?? "auto");
            }
        }
        if (run.HasChildren()) style.InsertOrdered(run, WordXml.StyleOrder);

        OfficeXmlNode paragraph = style.CreateElement(WordXml.W, "pPr");
        if (source.ListId.HasValue) {
            OfficeXmlNode numberingProperties = paragraph.AddOrdered(WordXml.W, "numPr", WPPrView.Order);
            AppendValueChild(numberingProperties, "ilvl", FormatInt(source.ListLevel ?? 0)!);
            AppendValueChild(numberingProperties, "numId", FormatInt(source.ListId.Value)!);
        }
        WriteParagraphDirection(paragraph, source.ParagraphDirection);
        if (source.Alignment.HasValue) paragraph.AddOrdered(WordXml.W, "jc", WPPrView.Order).SetAttribute(WordXml.W, "val", ToWordTextAlignment(source.Alignment.Value));
        if (source.LeftIndentTwips.HasValue || source.RightIndentTwips.HasValue || source.FirstLineIndentTwips.HasValue) {
            OfficeXmlNode indentation = paragraph.AddOrdered(WordXml.W, "ind", WPPrView.Order);
            indentation.SetAttribute(WordXml.W, "left", FormatInt(source.LeftIndentTwips));
            indentation.SetAttribute(WordXml.W, "right", FormatInt(source.RightIndentTwips));
            indentation.SetAttribute(WordXml.W, "hanging", source.FirstLineIndentTwips < 0 ? FormatInt(-source.FirstLineIndentTwips) : null);
            indentation.SetAttribute(WordXml.W, "firstLine", source.FirstLineIndentTwips >= 0 ? FormatInt(source.FirstLineIndentTwips) : null);
        }

        if (source.SpaceBeforeTwips.HasValue || source.SpaceAfterTwips.HasValue || source.LineSpacingTwips.HasValue) {
            OfficeXmlNode spacing = paragraph.AddOrdered(WordXml.W, "spacing", WPPrView.Order);
            spacing.SetAttribute(WordXml.W, "before", FormatInt(source.SpaceBeforeTwips));
            spacing.SetAttribute(WordXml.W, "after", FormatInt(source.SpaceAfterTwips));
            spacing.SetAttribute(WordXml.W, "line", FormatInt(ToWordLineSpacingValue(source.LineSpacingTwips)));
            spacing.SetAttribute(WordXml.W, "lineRule", ToWordLineSpacingRule(source.LineSpacingTwips, source.LineSpacingMultiple));
        }
        if (source.TabStops.Count > 0) {
            OfficeXmlNode tabs = paragraph.AddOrdered(WordXml.W, "tabs", WPPrView.Order);
            foreach (RtfTabStop tabStop in source.TabStops) {
                OfficeXmlNode tab = tabs.CreateElement(WordXml.W, "tab");
                tab.SetAttribute(WordXml.W, "val", ToWordTabAlignment(tabStop.Alignment).ToOpenXmlToken());
                tab.SetAttribute(WordXml.W, "leader", ToWordTabLeader(tabStop.Leader).ToOpenXmlToken());
                tab.SetAttribute(WordXml.W, "pos", FormatInt(tabStop.PositionTwips));
                tabs.Append(tab);
            }
        }
        if (source.PageBreakBefore.HasValue) paragraph.AddOrdered(WordXml.W, "pageBreakBefore", WPPrView.Order).SetAttribute(WordXml.W, "val", FormatOnOff(source.PageBreakBefore.Value));
        if (source.KeepWithNext.HasValue) paragraph.AddOrdered(WordXml.W, "keepNext", WPPrView.Order).SetAttribute(WordXml.W, "val", FormatOnOff(source.KeepWithNext.Value));
        if (source.KeepLinesTogether.HasValue) paragraph.AddOrdered(WordXml.W, "keepLines", WPPrView.Order).SetAttribute(WordXml.W, "val", FormatOnOff(source.KeepLinesTogether.Value));
        if (source.OutlineLevel.HasValue) paragraph.AddOrdered(WordXml.W, "outlineLvl", WPPrView.Order).SetAttribute(WordXml.W, "val", FormatInt(source.OutlineLevel.Value));
        ApplyStyleParagraphPaint(paragraph, source, document);
        WriteParagraphFrame(paragraph, source.Frame,
            source.Frame.HasAnyValue && source.BasedOnStyleId is int basedOn ? document.GetStyleFrame(basedOn) : null);
        if (paragraph.HasChildren()) style.InsertOrdered(paragraph, WordXml.StyleOrder);
        return style;
    }

    /// <summary>Writes the character formatting that styles and list markers share.</summary>
    private static void WriteRunProperties(OfficeXmlNode run, RtfDocument document, bool? bold, bool? italic, OfficeTextDecorationStyle? underline, OfficeLength? size, int? fontId, int? colorIndex) {
        if (bold.HasValue) run.AddOrdered(WordXml.W, "b", WRPrView.Order).SetAttribute(WordXml.W, "val", FormatOnOff(bold.Value));
        if (italic.HasValue) run.AddOrdered(WordXml.W, "i", WRPrView.Order).SetAttribute(WordXml.W, "val", FormatOnOff(italic.Value));
        if (underline.HasValue) run.AddOrdered(WordXml.W, "u", WRPrView.Order).SetAttribute(WordXml.W, "val", ToUnderlineToken(ToWordUnderlineStyle(underline.Value)));
        if (size.HasValue) run.AddOrdered(WordXml.W, "sz", WRPrView.Order).SetAttribute(WordXml.W, "val", (size.Value.ToPoints() * 2d).ToString("0.##", CultureInfo.InvariantCulture));
        if (fontId.HasValue && TryGetFontName(document, fontId.Value, out string? fontName)) {
            OfficeXmlNode fonts = run.AddOrdered(WordXml.W, "rFonts", WRPrView.Order);
            fonts.SetAttribute(WordXml.W, "ascii", fontName);
            fonts.SetAttribute(WordXml.W, "hAnsi", fontName);
            fonts.SetAttribute(WordXml.W, "eastAsia", fontName);
            fonts.SetAttribute(WordXml.W, "cs", fontName);
        }
        if (colorIndex.HasValue) {
            string? color = GetColorHex(document, colorIndex.Value);
            if (color != null || colorIndex == 0) run.AddOrdered(WordXml.W, "color", WRPrView.Order).SetAttribute(WordXml.W, "val", color ?? "auto");
        }
    }

    private static void ApplyStyleParagraphPaint(OfficeXmlNode paragraph, RtfStyle source, RtfDocument document) {
        SetOptional("contextualSpacing", source.ContextualSpacing);
        SetOptional("widowControl", source.WidowControl);
        SetOptional("suppressLineNumbers", source.SuppressLineNumbers);
        SetOptional("suppressAutoHyphens", !source.AutoHyphenation);
        if (source.SpacingBeforeAuto.HasValue || source.SpacingAfterAuto.HasValue) {
            OfficeXmlNode spacing = paragraph.GetOrAddChild(WordXml.W, "spacing", WPPrView.Order);
            if (source.SpacingBeforeAuto.HasValue) spacing.SetAttribute(WordXml.W, "beforeAutospacing", FormatOnOff(source.SpacingBeforeAuto.Value));
            if (source.SpacingAfterAuto.HasValue) spacing.SetAttribute(WordXml.W, "afterAutospacing", FormatOnOff(source.SpacingAfterAuto.Value));
        }
        WriteShading(paragraph, WPPrView.Order, document, source.BackgroundColorIndex, source.ShadingForegroundColorIndex,
            ToWordShadingPercent(source.ShadingPatternPercent) ?? ToWordShadingPattern(source.ShadingPattern));
        if (source.TopBorder.HasAnyValue || source.LeftBorder.HasAnyValue || source.BottomBorder.HasAnyValue || source.RightBorder.HasAnyValue ||
            source.BetweenBorder.HasAnyValue) {
            OfficeXmlNode borders = paragraph.AddOrdered(WordXml.W, "pBdr", WPPrView.Order);
            // Word replaces a whole side, so a side that states only its colour or width takes the rest from the parent style.
            RtfParagraph? effective = source.Kind == RtfStyleKind.Paragraph ? document.GetParagraphFormatting(new RtfParagraph { StyleId = source.Id }) : null;
            AppendBorder("top", source.TopBorder, effective?.TopBorder ?? source.TopBorder);
            AppendBorder("left", source.LeftBorder, effective?.LeftBorder ?? source.LeftBorder);
            AppendBorder("bottom", source.BottomBorder, effective?.BottomBorder ?? source.BottomBorder);
            AppendBorder("right", source.RightBorder, effective?.RightBorder ?? source.RightBorder);
            AppendBorder("between", source.BetweenBorder, effective?.BetweenBorder ?? source.BetweenBorder);
            if (!borders.HasChildren()) borders.Remove();

            void AppendBorder(string side, RtfParagraphBorder authored, RtfParagraphBorder border) {
                if (authored.HasAnyValue && border.DirectStyle.HasValue) borders.Append(CreateWordParagraphBorder(borders, side, border, document));
            }
        }

        void SetOptional(string name, bool? value) {
            if (value.HasValue) SetParagraphToggle(paragraph, name, value);
        }
    }

    private static OfficeXmlNode CreateWordParagraphBorder(OfficeXmlNode borders, string side, RtfParagraphBorder border, RtfDocument document) {
        OfficeXmlNode node = borders.CreateElement(WordXml.W, side);
        WriteBorder(node, border.Style, border.WidthTwips, border.ColorIndex, document);
        if (border.Space is { } space) node.SetAttribute(WordXml.W, "space", Math.Min(31D, Math.Max(0D, Math.Round(space.ToPoints()))).ToString(CultureInfo.InvariantCulture));
        return node;
    }

    private static void ApplyRtfNumbering(RtfDocument source, WordDocument destination) {
        RtfDocumentWriter.EffectiveListTables effectiveLists = RtfDocumentWriter.BuildEffectiveListTables(source);
        if (effectiveLists.Definitions.Count == 0 && effectiveLists.Overrides.Count == 0) return;
        OfficeXmlNode numbering = WordConverterNodes.CreateDetachedNumbering();
        var pictures = new WordPictureBullets(source, destination, numbering);
        foreach (RtfListDefinition definition in effectiveLists.Definitions) {
            OfficeXmlNode abstractNum = numbering.CreateElement(WordXml.W, "abstractNum");
            abstractNum.SetAttribute(WordXml.W, "abstractNumId", FormatInt(definition.Id));
            IReadOnlyList<RtfListLevel> levels = definition.Levels.Count == 0
                ? new[] { new RtfListLevel(0, RtfListKind.Decimal) }
                : definition.Levels;
            foreach (RtfListLevel sourceLevel in levels) {
                abstractNum.Append(CreateWordListLevel(abstractNum, sourceLevel, source, pictures));
            }

            numbering.Append(abstractNum);
        }

        foreach (RtfListOverride item in effectiveLists.Overrides) {
            OfficeXmlNode instance = numbering.CreateElement(WordXml.W, "num");
            instance.SetAttribute(WordXml.W, "numId", FormatInt(item.Id));
            AppendValueChild(instance, "abstractNumId", FormatInt(item.ListId)!);
            for (int levelIndex = 0; levelIndex < item.LevelOverrides.Count; levelIndex++) {
                RtfListLevelOverride sourceOverride = item.LevelOverrides[levelIndex];
                OfficeXmlNode levelOverride = instance.CreateElement(WordXml.W, "lvlOverride");
                levelOverride.SetAttribute(WordXml.W, "ilvl", FormatInt(sourceOverride.LevelIndex ?? levelIndex));
                if (sourceOverride.OverrideStartAt == true && sourceOverride.StartAt.HasValue) {
                    AppendValueChild(levelOverride, "startOverride", FormatInt(sourceOverride.StartAt.Value)!);
                }
                if (sourceOverride.OverrideFormat == true && sourceOverride.Formatting != null) {
                    RtfListLevel formatting = source.ResolveListFormatting(new RtfParagraph { ListId = item.Id, ListLevel = sourceOverride.LevelIndex ?? levelIndex })!.Level;
                    levelOverride.Append(CreateWordListLevel(levelOverride, formatting, source, pictures));
                }
                instance.Append(levelOverride);
            }

            numbering.Append(instance);
        }

        destination.SetNumberingNode(numbering);
    }

    private static void CopyParagraphStyleAndNumbering(WordParagraph source, RtfParagraph destination, RtfDocument document) {
        if (!string.IsNullOrWhiteSpace(source.StyleId)) destination.StyleId = FindRtfStyleId(document, source.StyleId!, RtfStyleKind.Paragraph);
        int? listId = source._listNumberId;
        if (!listId.HasValue) return;
        destination.ListId = listId;
        destination.ListLevel = source.ListItemLevel ?? 0;
        RtfListOverride? listOverride = document.ListOverrides.FirstOrDefault(item => item.Id == listId.Value);
        destination.ListDefinitionId = listOverride?.ListId;
        RtfListDefinition? definition = listOverride == null ? null : document.ListDefinitions.FirstOrDefault(item => item.Id == listOverride.ListId);
        RtfListLevel? level = definition?.Levels.FirstOrDefault(item => item.LevelIndex == destination.ListLevel);
        destination.ListKind = level?.Kind ?? RtfListKind.Decimal;
    }

    private static void ApplyParagraphStyleAndNumbering(WordParagraph destination, RtfParagraph source, RtfDocument document, int? projectedNumberId) {
        if (source.StyleId.HasValue && HasRtfStyle(document, source.StyleId.Value, RtfStyleKind.Paragraph)) destination.StyleId(GetWordStyleId(source.StyleId.Value, RtfStyleKind.Paragraph));
        int? listId = projectedNumberId ?? source.ListId;
        if (!listId.HasValue) return;
        OfficeXmlNode numberingProperties = WordXmlEdits.ReplaceChild(GetOrAddParagraphProperties(destination), "numPr", WPPrView.Order);
        AppendValueChild(numberingProperties, "ilvl", FormatInt(source.ListLevel ?? 0)!);
        AppendValueChild(numberingProperties, "numId", FormatInt(listId.Value)!);
    }

    private static int? FindRtfStyleId(RtfDocument document, string name, RtfStyleKind kind) =>
        document.Styles.FirstOrDefault(style => style.Kind == kind && string.Equals(style.SourceId, name, StringComparison.Ordinal))?.Id;

    private static bool HasRtfStyle(RtfDocument document, int id, RtfStyleKind kind) =>
        document.Styles.Any(style => style.Id == id && style.Kind == kind);

    private static string GetWordStyleId(int id, RtfStyleKind kind) => "Rtf" + (kind == RtfStyleKind.Character ? "C" : kind == RtfStyleKind.Table ? "T" : "P") + id.ToString(CultureInfo.InvariantCulture);
    private static void ValidateWordListLevel(int levelIndex) {
        if (levelIndex < 0 || levelIndex > MaximumWordListLevel) {
            throw new InvalidDataException($"Word numbering level {levelIndex} is outside the supported range 0-{MaximumWordListLevel}.");
        }
    }
    private static int? ResolveStyleReference(string? id, IReadOnlyDictionary<string, int> ids) => id != null && ids.TryGetValue(id, out int value) ? value : null;
    // Style kinds are w:type tokens.
    private static RtfStyleKind ToRtfStyleKind(string? kind) => kind == "character" ? RtfStyleKind.Character : kind == "table" ? RtfStyleKind.Table : RtfStyleKind.Paragraph;
    private static string ToWordStyleKind(RtfStyleKind kind) => kind == RtfStyleKind.Character ? "character" : kind == RtfStyleKind.Table ? "table" : "paragraph";
    /// <summary>An on/off property: null when missing, on when it has no value.</summary>
    private static bool? ReadToggle(OfficeXmlNode value) => value.IsNone ? null : value.IsOn();
    private static int? ParseInt(string? value) => int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) ? parsed : null;
    private static int? Negate(int? value) => value.HasValue ? -value.Value : null;
    private static string? FormatInt(int? value) => value?.ToString(CultureInfo.InvariantCulture);
    private static string FormatOnOff(bool value) => value ? "true" : "false";
    // Alignments are w:jc tokens.
    private static OfficeAlignment? ToRtfTextAlignment(string? value) => value switch {
        null => null,
        "start" => OfficeAlignment.Start,
        "end" => OfficeAlignment.End,
        "center" => OfficeAlignment.Center,
        "right" => OfficeAlignment.Right,
        "both" or "lowKashida" or "mediumKashida" or "highKashida" => OfficeAlignment.Justify,
        "distribute" or "thaiDistribute" => OfficeAlignment.Distribute,
        _ => OfficeAlignment.Left
    };

    private static string ToWordTextAlignment(OfficeAlignment value) =>
        WordParagraphAlignmentTokens.ToToken(WordTextFormattingMaps.ToWord(value, null));
    private static OfficeHorizontalAlignment? ToRtfListAlignment(OfficeHorizontalAlignment? value) => value switch {
        OfficeHorizontalAlignment.Center => OfficeHorizontalAlignment.Center,
        OfficeHorizontalAlignment.Right => OfficeHorizontalAlignment.Right,
        OfficeHorizontalAlignment.Left => OfficeHorizontalAlignment.Left,
        _ => null
    };
    private static string ToWordListAlignment(OfficeHorizontalAlignment value) => value == OfficeHorizontalAlignment.Center ? "center" : value == OfficeHorizontalAlignment.Right ? "right" : "left";
    // Follow characters are w:suff tokens.
    private static RtfListLevelFollowCharacter? ToRtfFollowCharacter(string? value) => value == "space" ? RtfListLevelFollowCharacter.Space : value == "nothing" ? RtfListLevelFollowCharacter.Nothing : value != null ? RtfListLevelFollowCharacter.Tab : null;
    private static string ToWordFollowCharacter(RtfListLevelFollowCharacter value) => value == RtfListLevelFollowCharacter.Space ? "space" : value == RtfListLevelFollowCharacter.Nothing ? "nothing" : "tab";
    // Number formats are w:numFmt tokens.
    private static int? ToRtfNumberFormat(string? value) => value switch {
        null => null,
        "bullet" => 23,
        "none" => 255,
        _ => LegacyDocWordValues.TryParseXml<LegacyDocNumberFormat>(value) is { } format ? LegacyDocNumberFormatMapper.ToNfc(format) ?? 0 : 0
    };
    private static string ToWordNumberFormat(RtfListLevel level) {
        if (level.Kind == RtfListKind.Bullet || level.NumberFormat == 23) return "bullet";
        if (level.NumberFormat == 255) return "none";
        return level.NumberFormat is >= 0 and < 255 && LegacyDocNumberFormatMapper.FromNfc((byte)level.NumberFormat.Value) is { } format ? format.ToXml() : "decimal";
    }
    private static string DefaultLevelText(RtfListLevel level) => level.Kind == RtfListKind.Bullet ? "•" : "%" + (level.LevelIndex + 1).ToString(CultureInfo.InvariantCulture) + ".";
}
