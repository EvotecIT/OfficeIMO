using System.Xml.Linq;
using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    private sealed class PowerPointToOdpTextConversionState {
        internal OdpDocument Document = null!;
        internal IReadOnlyList<string> SlideNames = Array.Empty<string>();
        internal PowerPointPartRef Slide;
        internal int Paragraphs;
        internal int TextRuns;
        internal int LineBreaks;
        internal int Fields;
        internal int Equations;
        internal int ListParagraphs;
        internal int ApproximatedLists;
        internal Dictionary<(string, OdpListLabel, int), string> ListStyles { get; } = new();
        internal Dictionary<(string, string, string?), string> DateStyles { get; } = new();
        internal int FirstSlideNumber = 1;
        internal int KeptFields;
        internal int UnsupportedParagraphLayout;
        internal int ApproximatedAlignments;
        internal int SkippedBasicFormatting;
        internal int UnsupportedHyperlinkTooltips;
        internal int UnsupportedRunInteractions;
        internal int ApproximatedTextDecorations;
    }

    private static void CopyPowerPointTableCellToOdp(
        PowerPointTableCell source,
        OdpTableCell target,
        PowerPointOdpSettings options,
        PowerPointToOdpTextConversionState state,
        Func<PowerPointTextRun, PowerPointParagraph, OfficeColor?> inheritedColor,
        bool bold) {
        OdpParagraph? firstParagraph = target.Paragraphs.FirstOrDefault();
        bool useFirstParagraph = firstParagraph != null;

        OdpParagraph AddParagraph() {
            if (!useFirstParagraph) return target.AddParagraph();
            useFirstParagraph = false;
            firstParagraph!.Text = string.Empty;
            return firstParagraph;
        }

        CopyPowerPointParagraphsToOdp(source.Paragraphs, AddParagraph, options, state, inheritedColor, bold);
    }

    private static void CopyPowerPointParagraphsToOdp(
        IReadOnlyList<PowerPointParagraph> sourceParagraphs,
        Func<OdpParagraph> addParagraph,
        PowerPointOdpSettings options,
        PowerPointToOdpTextConversionState state,
        Func<PowerPointTextRun, PowerPointParagraph, OfficeColor?>? inheritedColor = null,
        bool bold = false,
        PowerPointTextBox? textBox = null,
        bool placeholder = false) {
        var lists = new OdpListWriter(state.Document, state.ListStyles);
        var numbering = new PowerPointParagraphNumberingState();
        (double scale, double lineReduction) = ReadShrinking(textBox);
        foreach (PowerPointParagraph sourceParagraph in sourceParagraphs) {
            OdpParagraph targetParagraph = addParagraph();
            PowerPointEffectiveParagraphStyle layout = textBox != null ? PowerPointEffectiveRunStyleResolver.ResolveParagraphFormatting(sourceParagraph, textBox)
                : new PowerPointEffectiveParagraphStyle(new[] { sourceParagraph.PropertiesElement });
            if (ApplyPowerPointParagraphLayout(sourceParagraph, layout, targetParagraph, lineReduction)) {
                state.ApproximatedAlignments++;
            }
            OfficeXmlNode listStyle = textBox == null ? default : PowerPointEffectiveRunStyleResolver.TextBoxListStyle(textBox);
            OfficeXmlNode masterStyle = textBox == null ? default : PowerPointEffectiveRunStyleResolver.TextBoxMasterStyle(textBox);
            OfficeColor? textColor = null;
            IReadOnlyList<PowerPointParagraphInline> inlineNodes = sourceParagraph.ShownInlineNodes;
            if (inlineNodes.Count == 0) {
                targetParagraph.Text = sourceParagraph.Text;
            } else {
                foreach (PowerPointParagraphInline inlineNode in inlineNodes) {
                    if (inlineNode.Kind == PowerPointParagraphInlineKind.LineBreak) {
                        targetParagraph.AddText("\n");
                        state.LineBreaks++;
                        continue;
                    }
                    if (inlineNode.Kind == PowerPointParagraphInlineKind.Field) {
                        if (inlineNode.Run == null) {
                            state.Fields++;
                            targetParagraph.AddText(inlineNode.Text);
                            continue;
                        }
                    }
                    if (inlineNode.IsEquation) {
                        targetParagraph.AddText(inlineNode.Text);
                        state.Equations++;
                        continue;
                    }
                    PowerPointTextRun run = inlineNode.Run!;
                    if (HasApproximatedPowerPointUnderline(run.UnderlineStyle)) {
                        state.ApproximatedTextDecorations++;
                    }
                    if (!options.IncludeBasicFormatting && HasBasicFormatting(run)) state.SkippedBasicFormatting++;
                    Uri? hyperlink = run.Hyperlink;
                    bool clickActionRepresented = run.ClickAction?.ActionUri is not { Length: > 0 } clickActionUri
                        || string.Equals(clickActionUri, "ppaction://hlinksldjump", StringComparison.OrdinalIgnoreCase);
                    if (run.HasClickInteraction && (hyperlink == null || !clickActionRepresented
                        || run.ClickSoundName != null || run.ClickStopsSound)) {
                        state.UnsupportedRunInteractions++;
                    }
                    if (run.HasMouseOverInteraction) state.UnsupportedRunInteractions++;
                    OfficeColor? color = run.Color is { IsThemeRole: false } ? null : inheritedColor?.Invoke(run, sourceParagraph);
                    textColor ??= color ?? (run.Color is { IsThemeRole: false } own ? own : null);
                    bool inheritsBold = bold && run.PropertiesElement.Attribute("b") == null;
                    PowerPointEffectiveRunStyle? inherited = textBox == null ? null
                        : PowerPointEffectiveRunStyleResolver.Resolve(run, sourceParagraph, listStyle, masterStyle);
                    if (hyperlink != null) {
                        OdpHyperlink link = targetParagraph.AddHyperlink(run.Text, MapPowerPointSlideHref(hyperlink, state.SlideNames));
                        ApplyPowerPointRun(run, link, options, PowerPointEffectiveRunStyleResolver.ResolveLinkColor(run, state.Slide) ?? color, inheritsBold, inherited);
                        if (scale < 1D && link.FontSize is { } linkSize) link.FontSize = Shrink(linkSize, scale);
                        if (!string.IsNullOrWhiteSpace(run.HyperlinkTooltip)) state.UnsupportedHyperlinkTooltips++;
                        if (inlineNode.Kind == PowerPointParagraphInlineKind.Field) CountField(inlineNode, link.Element, inherited);
                    } else {
                        OdpRun words = targetParagraph.AddRun(run.Text);
                        ApplyPowerPointRun(run, words, options, color, inheritsBold, inherited);
                        if (scale < 1D && words.FontSize is { } size) words.FontSize = Shrink(size, scale);
                        if (inlineNode.Kind == PowerPointParagraphInlineKind.Field) CountField(inlineNode, words.Element, inherited);
                    }
                    if (inlineNode.Kind != PowerPointParagraphInlineKind.Field) state.TextRuns++;
                }
            }
            if (options.IncludeBasicFormatting && string.IsNullOrEmpty(sourceParagraph.Text) && string.IsNullOrEmpty(targetParagraph.Text) &&
                (textBox != null ? PowerPointEffectiveRunStyleResolver.ResolveParagraph(sourceParagraph, listStyle, masterStyle).FontSizePoints
                    : sourceParagraph.Element.Child(OfficeXmlNamespaces.DrawingML, "endParaRPr").Int32Attribute("sz") / 100D) is double markSize) {
                // The paragraph itself gives an empty line its height: spans without text don't count.
                targetParagraph.FontSize = Shrink(OfficeLength.Points(markSize), scale);
            }
            (double labelledSize, double fontSize) = ReadFontSizes(sourceParagraph, textBox);
            ApplyPowerPointParagraphSpacing(layout, Shrink(OfficeLength.Points(fontSize), scale).ToPoints(), targetParagraph, placeholder);
            if (!ApplyPowerPointTabStops(layout, targetParagraph, state.Document)) state.UnsupportedParagraphLayout++;
            // PowerPoint shows no label, and counts no number, for a paragraph without text.
            if (inlineNodes.Any(static node => node.Text.Length > 0)) {
                OdpListPicture? picture = layout.IsPictureBullet ? StorePictureBullet(layout, sourceParagraph, labelledSize, state) : null;
                if (layout.IsPictureBullet && picture == null) state.UnsupportedParagraphLayout++;
                if (numbering.CreateMarker(layout) == null && !layout.IsPictureBullet) lists.End();
                else {
                    OfficeColor? labelColor = ReadBulletColor(sourceParagraph, textBox);
                    // PowerPoint gives the label of an ODP item the color of its first words, but that of a link keeps the color of ordinary text.
                    if (options.IncludeBasicFormatting && inlineNodes.First(static node => node.Text.Length > 0).Run?.Hyperlink != null) labelColor ??= textColor;
                    OdpListLabel label = CreateOdpListLabel(layout, labelledSize,
                        PowerPointEffectiveRunStyleResolver.ResolveThemeFontReference(layout.BulletFontFamily, sourceParagraph.OwnerPartRef), labelColor, out bool approximated) with { Picture = picture };
                    MatchLabelToText(targetParagraph, textColor);
                    lists.Add(targetParagraph.Element, label, numbering.LastNumber(layout.Level));
                    if (approximated) state.ApproximatedLists++;
                    else state.ListParagraphs++;
                }
            } else lists.End();
            state.Paragraphs++;
        }

        void CountField(PowerPointParagraphInline field, XElement words, PowerPointEffectiveRunStyle? inherited) {
            if (TryAddOdpField(field, words, state, inherited?.Language ?? field.Run?.Language)) state.KeptFields++;
            else state.Fields++;
        }
    }

    private static string MapPowerPointSlideHref(Uri href, IReadOnlyList<string> slideNames) {
        string value = href.OriginalString;
        const string prefix = "#slide-";
        if (!href.IsAbsoluteUri && value.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) &&
            int.TryParse(value.Substring(prefix.Length), NumberStyles.None, CultureInfo.InvariantCulture,
                out int oneBased) && oneBased >= 1 && oneBased <= slideNames.Count) {
            return "#" + Uri.EscapeDataString(slideNames[oneBased - 1]);
        }
        return value;
    }

    private static bool IsOdpField(XElement element) => OdtField.TryGetKind(element.Name, out _) ||
        element.Name.Namespace == OdfNamespaces.Presentation && element.Name.LocalName is "date-time" or "header" or "footer";

    private static void CopyOdpParagraphsToPowerPoint(
        OdpDocument document,
        IReadOnlyList<OdpParagraph> sourceParagraphs,
        Func<IEnumerable<string>, IReadOnlyList<PowerPointParagraph>> setParagraphs,
        IReadOnlyList<OdpSlide> slides,
        ICollection<(PowerPointTextRun Run, int SlideIndex)> pendingInternalLinks,
        PowerPointOdpSettings options,
        CultureInfo textCaseCulture,
        ref int paragraphs,
        ref int textRuns,
        ref int hyperlinks,
        ref int externalHyperlinks,
        ref int unsupportedHyperlinks,
        ref int unsupportedHyperlinkBehaviors,
        ref int approximatedRuns,
        ref int skippedBasicFormatting,
        ref int unsupportedWritingModes,
        ref int approximatedParagraphAlignments,
        ref int unsupportedMeasurements,
        ref int approximatedFontFamilyLists,
        ref int unsupportedFontFamilies,
        Func<string?, string?>? readField = null,
        OdpShape? owner = null,
        OdpTableCell? darkCell = null,
        OdpTableCell? cell = null,
        Dictionary<string, string>? bulletPictures = null,
        (string Type, string? Language, bool Exact)? dateField = null, Dictionary<XElement, bool>? fields = null, XElement? notes = null) {
        Dictionary<XElement, OdfParagraphPlacement>? placements = !options.IncludeBasicFormatting ? null
            : owner != null ? OdgPage.ReadParagraphPlacements(owner.Document, owner.Element)
            : cell != null ? OdgPage.ReadParagraphPlacements(cell.Presentation, cell.Element)
            : notes?.Descendants(OdfNamespaces.Draw + "frame").SelectMany(frame => OdgPage.ReadParagraphPlacements(document, frame)).GroupBy(static pair => pair.Key).ToDictionary(static pair => pair.Key, static pair => pair.First().Value);
        bool placeholder = owner?.Element.Attribute(OdfNamespaces.Presentation + "class") != null;
        var numbering = new Dictionary<int, (long Number, int Start, PowerPointNumberingScheme Scheme)>();
        OdpInlineLeaf[][] sourceInlineNodes = sourceParagraphs
            .Select(paragraph => FlattenOdpInlineNodes(paragraph.InlineNodes).ToArray())
            .ToArray();
        // Inline nodes rebuild their paragraph's runs and breaks, so the seeded paragraph
        // must not already hold that text: a multi-line seed writes runs and a:br of its own.
        IReadOnlyList<PowerPointParagraph> targetParagraphs =
            setParagraphs(sourceParagraphs.Select((paragraph, index) =>
                sourceInlineNodes[index].Length > 0 ? string.Empty : paragraph.Text));
        int paragraphCount = Math.Min(sourceParagraphs.Count, targetParagraphs.Count);
        for (int index = 0; index < paragraphCount; index++) {
            OdpParagraph sourceParagraph = sourceParagraphs[index];
            PowerPointParagraph targetParagraph = targetParagraphs[index];
            unsupportedMeasurements += ApplyOdpParagraphLayout(
                sourceParagraph,
                targetParagraph,
                ref unsupportedWritingModes,
                ref approximatedParagraphAlignments);
            if (placements != null && placements.TryGetValue(sourceParagraph.Element, out OdfParagraphPlacement? placement))
                unsupportedMeasurements += ApplyOdpPlacement(sourceParagraph, placement, targetParagraph, placeholder, numbering, document, bulletPictures ?? new Dictionary<string, string>());
            if (placeholder) targetParagraph.Alignment ??= OfficeAlignment.Left;
            OdpInlineLeaf[] inlineNodes = sourceInlineNodes[index];
            var convertedLinks = new HashSet<OdpHyperlink>();
            var linkedTargets = new HashSet<OdpHyperlink>();
            var unsupportedLinks = new HashSet<OdpHyperlink>();
            IReadOnlyList<PowerPointTextRun> existingRuns = targetParagraph.Runs;
            bool useExistingRun = existingRuns.Count > 0;
            var textCaseRunGroup = new List<PowerPointTextRun>();
            OfficeTextCase? groupedTextCase = null;

            void FlushTextCaseRunGroup() {
                if (textCaseRunGroup.Count == 0 || !groupedTextCase.HasValue) {
                    textCaseRunGroup.Clear();
                    groupedTextCase = null;
                    return;
                }
                IReadOnlyList<string> transformed = OfficeTextCaseTransformer.ApplySegments(
                    textCaseRunGroup.Select(run => run.Text).ToList(),
                    groupedTextCase.Value,
                    textCaseCulture);
                for (int runIndex = 0; runIndex < textCaseRunGroup.Count; runIndex++) {
                    textCaseRunGroup[runIndex].Text = transformed[runIndex];
                }
                textCaseRunGroup.Clear();
                groupedTextCase = null;
            }

            void QueueTextCaseRuns(
                IReadOnlyList<PowerPointTextRun> targetRuns,
                OfficeTextCase? transform,
                bool containsLineBreak) {
                OfficeTextCase? textCase = transform switch {
                    OfficeTextCase.Capitalize => OfficeTextCase.Capitalize,
                    OfficeTextCase.Lowercase => OfficeTextCase.Lowercase,
                    _ => null
                };
                if (!options.IncludeBasicFormatting || !textCase.HasValue) {
                    FlushTextCaseRunGroup();
                    return;
                }
                if (groupedTextCase.HasValue && groupedTextCase.Value != textCase.Value) {
                    FlushTextCaseRunGroup();
                }
                groupedTextCase = textCase;
                if (containsLineBreak) {
                    FlushTextCaseRunGroup();
                    foreach (PowerPointTextRun targetRun in targetRuns) {
                        groupedTextCase = textCase;
                        textCaseRunGroup.Add(targetRun);
                        FlushTextCaseRunGroup();
                    }
                } else {
                    textCaseRunGroup.AddRange(targetRuns);
                }
            }

            PowerPointTextRun AddInlineRun(string text) {
                PowerPointTextRun result = useExistingRun
                    ? existingRuns[0]
                    : targetParagraph.AddText(string.Empty);
                useExistingRun = false;
                result.Text = text;
                return result;
            }

            IReadOnlyList<PowerPointTextRun> AddInlineRuns(string text) {
                string[] segments = (text ?? string.Empty)
                    .Replace("\r\n", "\n")
                    .Replace('\r', '\n')
                    .Split('\n');
                var runs = new List<PowerPointTextRun>(segments.Length);
                for (int segmentIndex = 0; segmentIndex < segments.Length; segmentIndex++) {
                    if (segmentIndex > 0) targetParagraph.AddLineBreak();
                    if (segments[segmentIndex].Length > 0 || segments.Length == 1) {
                        runs.Add(AddInlineRun(segments[segmentIndex]));
                    }
                }
                return runs;
            }

            if (inlineNodes.Length == 0) {
                // A multi-line seed is one run per line; each line carries the paragraph formatting.
                IReadOnlyList<PowerPointTextRun> runs = useExistingRun
                    ? existingRuns
                    : new[] { targetParagraph.AddText(string.Empty) };
                foreach (PowerPointTextRun run in runs) {
                    unsupportedMeasurements += ApplyOdpParagraphFormatting(sourceParagraph, run, options,
                        ref approximatedFontFamilyLists, ref unsupportedFontFamilies);
                }
                QueueTextCaseRuns(runs, sourceParagraph.TextCase, containsLineBreak: runs.Count > 1);
            } else {
                foreach (OdpInlineLeaf leaf in inlineNodes) {
                    OdpInlineNode node = leaf.Node;
                    bool isPageNumber = node.QualifiedName == OdpPageNumberField.ToString(), isSlideNumber = isPageNumber && IsSlideNumber(node.Element!);
                    string text = (isPageNumber && !isSlideNumber ? null : readField?.Invoke(node.QualifiedName)) ?? node.Text;
                    string? fieldType = isSlideNumber ? "slidenum" : node.Element == null ? null
                        : node.Element.Name == OdfNamespaces.Presentation + "date-time" ? dateField?.Type : ReadOdpDateField(document, node.Element);
                    bool keepsField = fieldType != null && (isSlideNumber || (node.Element!.Name == OdfNamespaces.Presentation + "date-time" ? dateField is { Exact: true } :
                        IsSameDateForm(document, node.Element, fieldType)));
                    if (fields != null && node.Element != null && (fieldType != null || IsOdpField(node.Element))) fields[node.Element] = keepsField;
                    IReadOnlyList<PowerPointTextRun> targetRuns;
                    if (fieldType != null) {
                        PowerPointTextRun field = targetParagraph.AddField(fieldType, text);
                        string? language = isSlideNumber ? null : node.Element!.Name == OdfNamespaces.Presentation + "date-time" ? dateField?.Language
                            : ReadOdpDateLanguage(document, (string?)node.Element.Attribute(OdfNamespaces.Style + "data-style-name"), node.Element);
                        if (language != null) field.Language = language;
                        targetRuns = new[] { field };
                        useExistingRun = false;
                    } else {
                        targetRuns = AddInlineRuns(text);
                    }
                    OfficeTextCase? effectiveTransform = leaf.Run?.TextCase
                        ?? leaf.StyleLink?.TextCase ?? sourceParagraph.TextCase;
                    if (leaf.Run != null) {
                        foreach (PowerPointTextRun targetRun in targetRuns) {
                            unsupportedMeasurements += ApplyOdpRun(leaf.Run, sourceParagraph, targetRun, options,
                                ref approximatedFontFamilyLists, ref unsupportedFontFamilies);
                        }
                        if (!options.IncludeBasicFormatting && HasBasicFormatting(leaf.Run)) skippedBasicFormatting++;
                    } else if (leaf.StyleLink != null) {
                        foreach (PowerPointTextRun targetRun in targetRuns) {
                            unsupportedMeasurements += ApplyOdpHyperlink(leaf.StyleLink, sourceParagraph, targetRun, options,
                                ref approximatedFontFamilyLists, ref unsupportedFontFamilies);
                        }
                        if (!options.IncludeBasicFormatting && HasBasicFormatting(leaf.StyleLink)) skippedBasicFormatting++;
                    } else {
                        foreach (PowerPointTextRun targetRun in targetRuns) {
                            unsupportedMeasurements += ApplyOdpParagraphFormatting(sourceParagraph, targetRun, options,
                                ref approximatedFontFamilyLists, ref unsupportedFontFamilies);
                        }
                    }
                    if (node.Kind == OdpInlineNodeKind.Other && !keepsField) approximatedRuns++;
                    OdpHyperlink? hyperlink = leaf.TargetLink;
                    if (options.IncludeBasicFormatting && (leaf.Run?.UnderlineColor ?? leaf.StyleLink?.UnderlineColor ?? sourceParagraph.UnderlineColor) is { A: > 0 } underlineColor)
                        foreach (PowerPointTextRun targetRun in targetRuns) if (targetRun.Underline) targetRun.SetUnderlineFill(underlineColor);
                    // PowerPoint underlines every link, also one whose style says that it has no underline.
                    if (hyperlink != null && options.IncludeBasicFormatting &&
                        (leaf.Run?.NativeUnderlineStyle ?? hyperlink.NativeUnderlineStyle) == OdfTextDecorationStyle.None)
                        foreach (PowerPointTextRun targetRun in targetRuns) targetRun.SetUnderlineFill(null);
                    // Text without a color of its own is white in a dark cell.
                    if (darkCell != null && hyperlink == null && OdfTextStyleResolver.HasAutomaticColor(OdfTextStyleResolver.Resolve(darkCell.Presentation.Styles,
                            leaf.Run?.Element ?? leaf.StyleLink?.Element ?? sourceParagraph.Element, darkCell.Element)))
                        foreach (PowerPointTextRun targetRun in targetRuns) targetRun.Color = OfficeColor.White;
                    // LibreOffice shows a link that states no color of its own in dark blue.
                    if (hyperlink != null && options.IncludeBasicFormatting && leaf.Run?.Color == null && hyperlink.Color == null)
                        foreach (PowerPointTextRun targetRun in targetRuns) targetRun.Color = OfficeColor.FromRgb(0, 0, 128);
                    if (hyperlink != null) {
                        if (convertedLinks.Add(hyperlink)
                            && (!string.IsNullOrWhiteSpace(hyperlink.TargetFrameName)
                                || !string.IsNullOrWhiteSpace(hyperlink.ShowBehavior))) {
                            unsupportedHyperlinkBehaviors++;
                        }
                        if (TryResolveSlideFragment(hyperlink.Href, slides, out int targetSlideIndex)) {
                            foreach (PowerPointTextRun targetRun in targetRuns) {
                                pendingInternalLinks.Add((targetRun, targetSlideIndex));
                            }
                            if (linkedTargets.Add(hyperlink)) hyperlinks++;
                        } else if (!hyperlink.Href.StartsWith("#", StringComparison.Ordinal)
                            && Uri.TryCreate(hyperlink.Href, UriKind.RelativeOrAbsolute, out Uri? uri)) {
                            foreach (PowerPointTextRun targetRun in targetRuns) targetRun.Hyperlink(uri);
                            if (linkedTargets.Add(hyperlink)) {
                                hyperlinks++;
                                if (IsExternalOdfHref(hyperlink.Href)) externalHyperlinks++;
                            }
                        } else {
                            if (unsupportedLinks.Add(hyperlink)) unsupportedHyperlinks++;
                        }
                    }
                    QueueTextCaseRuns(
                        targetRuns,
                        effectiveTransform,
                        node.Text.IndexOfAny(new[] { '\r', '\n' }) >= 0);
                    textRuns += targetRuns.Count;
                }
            }
            FlushTextCaseRunGroup();
            if (!options.IncludeBasicFormatting && HasBasicFormatting(sourceParagraph)) skippedBasicFormatting++;
            paragraphs++;
        }
    }

    private static int ApplyOdpRun(OdpRun source, OdpParagraph paragraph, PowerPointTextRun target,
        PowerPointOdpSettings options,
        ref int approximatedFontFamilyLists, ref int unsupportedFontFamilies) {
        if (!options.IncludeBasicFormatting) return 0;
        target.Bold = source.Bold ?? paragraph.Bold ?? false;
        target.Italic = source.Italic ?? paragraph.Italic ?? false;
        ApplyOdpRunSemantics(
            source.Underline ?? paragraph.Underline,
            source.NativeUnderlineStyle ?? paragraph.NativeUnderlineStyle,
            source.NativeUnderlineType ?? paragraph.NativeUnderlineType,
            source.Strikethrough ?? paragraph.Strikethrough,
            source.NativeLineThroughStyle ?? paragraph.NativeLineThroughStyle,
            source.NativeLineThroughType ?? paragraph.NativeLineThroughType,
            source.Baseline ?? paragraph.Baseline,
            source.TextCase ?? paragraph.TextCase,
            source.SmallCaps ?? paragraph.SmallCaps,
            target);
        OdfLength? fontSize = source.FontSizeValue ?? paragraph.FontSizeValue;
        int unsupported = ApplyOdpFontSize(fontSize, target, paragraph);
        string? fontFamily = SelectOdfFontFamily(source.FontFamily ?? paragraph.FontFamily,
            ref approximatedFontFamilyLists, ref unsupportedFontFamilies);
        if (fontFamily != null) target.FontFamily = fontFamily;
        OfficeColor? color = source.Color ?? paragraph.Color;
        if (color.HasValue) target.Color = color.Value;
        OfficeColor? background = source.HasTextBackgroundOverride
            ? source.BackgroundColor : paragraph.BackgroundColor;
        if (background.HasValue) target.BackgroundColor = background.Value;
        return unsupported;
    }

    private static int ApplyOdpHyperlink(OdpHyperlink source, OdpParagraph paragraph,
        PowerPointTextRun target, PowerPointOdpSettings options,
        ref int approximatedFontFamilyLists, ref int unsupportedFontFamilies) {
        if (!options.IncludeBasicFormatting) return 0;
        target.Bold = source.Bold ?? paragraph.Bold ?? false;
        target.Italic = source.Italic ?? paragraph.Italic ?? false;
        ApplyOdpRunSemantics(
            source.Underline ?? paragraph.Underline,
            source.NativeUnderlineStyle ?? paragraph.NativeUnderlineStyle,
            source.NativeUnderlineType ?? paragraph.NativeUnderlineType,
            source.Strikethrough ?? paragraph.Strikethrough,
            source.NativeLineThroughStyle ?? paragraph.NativeLineThroughStyle,
            source.NativeLineThroughType ?? paragraph.NativeLineThroughType,
            source.Baseline ?? paragraph.Baseline,
            source.TextCase ?? paragraph.TextCase,
            source.SmallCaps ?? paragraph.SmallCaps,
            target);
        OdfLength? fontSize = source.FontSizeValue ?? paragraph.FontSizeValue;
        int unsupported = ApplyOdpFontSize(fontSize, target, paragraph);
        string? fontFamily = SelectOdfFontFamily(source.FontFamily ?? paragraph.FontFamily,
            ref approximatedFontFamilyLists, ref unsupportedFontFamilies);
        if (fontFamily != null) target.FontFamily = fontFamily;
        OfficeColor? color = source.Color ?? paragraph.Color;
        if (color.HasValue) target.Color = color.Value;
        OfficeColor? background = source.HasTextBackgroundOverride
            ? source.BackgroundColor : paragraph.BackgroundColor;
        if (background.HasValue) target.BackgroundColor = background.Value;
        return unsupported;
    }

    private static int ApplyOdpParagraphFormatting(OdpParagraph source, PowerPointTextRun target,
        PowerPointOdpSettings options,
        ref int approximatedFontFamilyLists, ref int unsupportedFontFamilies) {
        if (!options.IncludeBasicFormatting) return 0;
        target.Bold = source.Bold == true;
        target.Italic = source.Italic == true;
        ApplyOdpRunSemantics(
            source.Underline,
            source.NativeUnderlineStyle,
            source.NativeUnderlineType,
            source.Strikethrough,
            source.NativeLineThroughStyle,
            source.NativeLineThroughType,
            source.Baseline,
            source.TextCase,
            source.SmallCaps,
            target);
        int unsupported = ApplyOdpFontSize(source.FontSizeValue, target, source);
        string? fontFamily = SelectOdfFontFamily(source.FontFamily,
            ref approximatedFontFamilyLists, ref unsupportedFontFamilies);
        if (fontFamily != null) target.FontFamily = fontFamily;
        if (source.Color.HasValue) target.Color = global::OfficeIMO.OfficeColor.Parse(source.Color.Value.ToString());
        if (source.BackgroundColor.HasValue) target.BackgroundColor = source.BackgroundColor.Value;
        return unsupported;
    }

    private static int ApplyOdpFontSize(OdfLength? fontSize, PowerPointTextRun target, OdpParagraph paragraph) {
        if (!fontSize.HasValue) return 0;
        if (!fontSize.Value.TryToPoints(out double points)) {
            string size = fontSize.Value.ToString();
            if (paragraph.FontSizeValue is not { } basis || !basis.TryToPoints(out points) || !size.EndsWith("%", StringComparison.Ordinal) ||
                !double.TryParse(size.Substring(0, size.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out double percent) || percent <= 0D) return 1;
            points *= percent / 100D;
        }
        target.FontSize = global::OfficeIMO.OfficeLength.Points(points);
        return 0;
    }

    private static bool HasApproximatedPowerPointUnderline(OfficeTextDecorationStyle? style) => style is
        OfficeTextDecorationStyle.Words or
        OfficeTextDecorationStyle.Thick or
        OfficeTextDecorationStyle.DottedHeavy or
        OfficeTextDecorationStyle.DashedHeavy or
        OfficeTextDecorationStyle.DashedLongHeavy or
        OfficeTextDecorationStyle.DotDashHeavy or
        OfficeTextDecorationStyle.DotDotDashHeavy or
        OfficeTextDecorationStyle.WavyHeavy;

    private static void ApplyOdpRunSemantics(
        bool? underline,
        OdfTextDecorationStyle? underlineStyle,
        OdfTextDecorationType? underlineType,
        bool? strike,
        OdfTextDecorationStyle? strikeStyle,
        OdfTextDecorationType? strikeType,
        OfficeTextBaseline? position,
        OfficeTextCase? transform,
        bool? smallCaps,
        PowerPointTextRun target) {
        target.UnderlineStyle = MapOdfUnderline(underline, underlineStyle, underlineType);
        bool hasStrike = strike == true && strikeStyle != OdfTextDecorationStyle.None && strikeType != OdfTextDecorationType.None;
        target.StrikethroughStyle = !hasStrike
            ? OfficeTextDecorationStyle.None
            : strikeType == OdfTextDecorationType.Double
                ? OfficeTextDecorationStyle.Double
                : OfficeTextDecorationStyle.Single;
        target.BaselinePercent = position switch {
            OfficeTextBaseline.Superscript => 30D,
            OfficeTextBaseline.Subscript => -25D,
            OfficeTextBaseline.Normal => 0D,
            _ => null
        };
        target.Capitalization = transform == OfficeTextCase.Uppercase
            ? OfficeCapitalization.AllCaps
            : smallCaps == true
                ? OfficeCapitalization.SmallCaps
                : OfficeCapitalization.None;
    }

    private static OfficeTextDecorationStyle? MapOdfUnderline(
        bool? enabled,
        OdfTextDecorationStyle? style,
        OdfTextDecorationType? type) {
        if (enabled != true || style == OdfTextDecorationStyle.None || type == OdfTextDecorationType.None) {
            return OfficeTextDecorationStyle.None;
        }
        if (type == OdfTextDecorationType.Double) {
            return style == OdfTextDecorationStyle.Wave
                ? OfficeTextDecorationStyle.WavyDouble
                : OfficeTextDecorationStyle.Double;
        }
        return style switch {
            OdfTextDecorationStyle.Dotted => OfficeTextDecorationStyle.Dotted,
            OdfTextDecorationStyle.Dash => OfficeTextDecorationStyle.Dashed,
            OdfTextDecorationStyle.LongDash => OfficeTextDecorationStyle.DashedLong,
            OdfTextDecorationStyle.DotDash => OfficeTextDecorationStyle.DotDash,
            OdfTextDecorationStyle.DotDotDash => OfficeTextDecorationStyle.DotDotDash,
            OdfTextDecorationStyle.Wave => OfficeTextDecorationStyle.Wavy,
            _ => OfficeTextDecorationStyle.Single
        };
    }

    private static string? SelectOdfFontFamily(string? value,
        ref int approximatedFontFamilyLists, ref int unsupportedFontFamilies) {
        if (string.IsNullOrWhiteSpace(value)) return null;
        if (!OdfFontFamilySyntax.TryParse(value, out OdfFontFamilySyntax? syntax)) {
            unsupportedFontFamilies++;
            return null;
        }
        if (syntax!.HasFallbacks) approximatedFontFamilyLists++;
        return syntax.PrimaryFamily;
    }

    private readonly record struct OdpInlineLeaf(OdpInlineNode Node, OdpRun? Run,
        OdpHyperlink? StyleLink, OdpHyperlink? TargetLink);

    private static IEnumerable<OdpInlineLeaf> FlattenOdpInlineNodes(
        IReadOnlyList<OdpInlineNode> nodes, OdpRun? run = null,
        OdpHyperlink? styleLink = null, OdpHyperlink? targetLink = null) {
        foreach (OdpInlineNode node in nodes) {
            if (node.Kind == OdpInlineNodeKind.Run) {
                if (node.Children.Count == 0) yield return new OdpInlineLeaf(node, node.Run, null, targetLink);
                else foreach (OdpInlineLeaf child in FlattenOdpInlineNodes(node.Children, node.Run, null, targetLink))
                    yield return child;
            } else if (node.Kind == OdpInlineNodeKind.Hyperlink) {
                if (node.Children.Count == 0) yield return new OdpInlineLeaf(node, null, node.Hyperlink, node.Hyperlink);
                else foreach (OdpInlineLeaf child in FlattenOdpInlineNodes(node.Children, null, node.Hyperlink, node.Hyperlink))
                    yield return child;
            } else {
                yield return new OdpInlineLeaf(node, run, styleLink, targetLink);
            }
        }
    }
}
