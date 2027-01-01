using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using System.Globalization;
using static OfficeIMO.PowerPoint.LegacyPpt.Internal.LegacyPptXml;
using static OfficeIMO.PowerPoint.LegacyPpt.Write.LegacyPptWriterXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    /// <summary>
    /// Text for a save that accepted loss: a copy of the text with the closest value the binary format has, and without
    /// the properties it has no field for.
    /// </summary>
    internal static partial class LegacyPptWriter {
        /// <summary>Builds the text of a shape, simplified when the format can't hold it and the save accepts that.</summary>
        private static LegacyPptWriterTextBoxContent BuildTextBoxContentOmittingLoss(PowerPointTextBox textBox,
            LegacyPptWriterFontCatalog fonts, LegacyPptWriterPictureBulletCatalog pictureBullets) {
            if (IsLayoutPrompt(textBox)) return BuildEmptyTextBoxContent(textBox, fonts);
            OfficeColor? styleColor = OmitsLoss ? textBox.ResolveStyleTextColorForExport() : null;
            bool shrinks = OmitsLoss && ShrinksLikeItsLayout(textBox);
            string? reason = shrinks ? "The text shrinks as its layout says." : "The text takes its color from the style of its shape.";
            LegacyPptWriterTextBoxContent? content;
            OfficeXmlNode inherited = CopyWithPlaceholderText(textBox, ref pictureBullets);
            if (!styleColor.HasValue && !shrinks && inherited.Exists
                && TryBuildTextBoxContent(inherited, textBox, fonts, pictureBullets, out content, out _)) return content!;
            if (TryBuildTextBoxContent(textBox, fonts, pictureBullets, out content, out string? refusal)) {
                if (inherited.Exists && OmitsLoss) return BuildSimplified(ref pictureBullets);
                if (!styleColor.HasValue && !shrinks) return content!;
            } else {
                reason = refusal;
            }
            OmitOrRefuse(PptFeature.RichText, "ppt-write-rich-text", reason);
            return BuildSimplified(ref pictureBullets);

            LegacyPptWriterTextBoxContent BuildSimplified(ref LegacyPptWriterPictureBulletCatalog bullets) {
                OfficeXmlNode shape = CopySimplifiedTextShape(textBox, fonts, ref bullets);
                if (styleColor.HasValue) WriteStyleTextColor(shape.Child(P, "txBody"), styleColor.Value);
                if (!TryBuildTextBoxContent(shape, textBox, fonts, bullets, out LegacyPptWriterTextBoxContent? simplified, out string? refused)) {
                    throw new NotSupportedException(refused);
                }
                return simplified!;
            }
        }

        // A layout or master can store the reduced size that the text of its placeholders shows.
        private static bool ShrinksLikeItsLayout(PowerPointTextBox textBox) =>
            PowerPointEffectiveRunStyleResolver.ResolveAutoFit(textBox, out bool inherited) is var autofit && inherited && autofit.Is(A, "normAutofit")
            && (autofit.Attribute("fontScale") ?? autofit.Attribute("lnSpcReduction")) != null;

        // The layout and master placeholders a slide's placeholder follows. A binary slide takes text values only from its
        // master's text styles, so the values of these shapes go to the slide's own text.
        private static IReadOnlyList<OfficeXmlNode> InheritedPlaceholders(PowerPointTextBox textBox) =>
            textBox.OwnerSlide == null || !textBox.HasPlaceholderShape ? Array.Empty<OfficeXmlNode>()
                : PowerPointEffectiveRunStyleResolver.EnumerateInheritedPlaceholders(textBox.XmlElement,
                    textBox.OwnerSlide.PartRef.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType)).Select(item => item.Shape).ToList();

        // A copy of a placeholder whose text states what the layout and master placeholders say about it, or none when they
        // say nothing or the shape has a list style of its own, which comes first.
        private static OfficeXmlNode CopyWithPlaceholderText(PowerPointTextBox textBox,
            ref LegacyPptWriterPictureBulletCatalog pictureBullets) {
            List<OfficeXmlNode> styles = PlaceholderTextStyles(textBox);
            OfficeXmlNode source = ResolveShapeForWrite(pictureBullets.View, textBox);
            if (styles.Count == 0 || HasChildren(PlaceholderListStyle(source))) return default;
            OfficeXmlNode copy = Copy(source);
            pictureBullets = pictureBullets.WithCopy(source, copy);
            MovePlaceholderDefaults(copy.Child(P, "txBody").Children(A, "p").ToList(), styles, ref pictureBullets);
            return copy;
        }

        // The list styles of the inherited placeholders. A placeholder without a place in the layout, which has the highest
        // index, is written as an ordinary shape and takes the text style of the master along.
        private static List<OfficeXmlNode> PlaceholderTextStyles(PowerPointTextBox textBox) {
            List<OfficeXmlNode> styles = InheritedPlaceholders(textBox).Select(PlaceholderListStyle).ToList();
            if (OmitsLoss && textBox.OwnerSlide != null && textBox.XmlElement.Path(P, "nvSpPr", "nvPr", "ph").UInt("idx") > int.MaxValue) {
                styles.Add(PowerPointEffectiveRunStyleResolver.TextBoxMasterStyle(textBox));
            }
            return styles.Where(HasChildren).ToList();
        }

        private static OfficeXmlNode PlaceholderListStyle(OfficeXmlNode shape) => shape.Child(P, "txBody").Child(A, "lstStyle");

        private static void MovePlaceholderDefaults(IReadOnlyList<OfficeXmlNode> paragraphs, IEnumerable<OfficeXmlNode> styles,
            ref LegacyPptWriterPictureBulletCatalog pictureBullets) {
            foreach (OfficeXmlNode style in styles) {
                OfficeXmlNode copy = Copy(style);
                foreach (OfficeXmlNode level in copy.Children().ToList()) level.RemoveChildren(A, "buBlip");
                foreach (OfficeXmlNode paragraph in paragraphs) MoveListDefaultsToParagraph(paragraph, copy, ref pictureBullets);
            }
        }

        // Gives a copied shape the text frame attributes it takes from its layout and master placeholders.
        private static void AddPlaceholderTextFrame(OfficeXmlNode copy, PowerPointTextBox textBox) {
            OfficeXmlNode own = copy.Child(P, "txBody").Child(A, "bodyPr");
            if (own.IsNone) return;
            foreach (OfficeXmlNode inherited in InheritedPlaceholders(textBox)) {
                foreach (OfficeXmlAttribute attribute in inherited.Child(P, "txBody").Child(A, "bodyPr").Attributes()) {
                    if (attribute.NamespaceUri.Length == 0 && own.Attribute(attribute.LocalName) == null) {
                        own.SetAttribute(attribute.LocalName, attribute.Value);
                    }
                }
            }
        }

        // Gives runs without a color the one of the shape's style, which the format has no field for.
        // Binary text has no transparency, so the color is written opaque like that of other simplified text.
        private static void WriteStyleTextColor(OfficeXmlNode body, OfficeColor styleColor) {
            OfficeColor color = OfficeColor.FromRgb(styleColor.R, styleColor.G, styleColor.B);
            foreach (OfficeXmlNode paragraph in body.Children(A, "p").ToList()) {
                foreach (OfficeXmlNode run in paragraph.Children().ToList()) {
                    if (!run.Is(A, "r") && !run.Is(A, "br") && !run.Is(A, "fld")) continue;
                    OfficeXmlNode properties = run.GetOrPrependChild(A, "rPr");
                    if (properties.Child(A, "solidFill").IsNone) AppendRgbFill(properties, color);
                }
            }
        }

        /// <summary>
        /// Whether a full rewrite writes this shape for an unused placeholder of the slide's layout. The slide keeps the
        /// empty placeholder; its text is a prompt that a slide never shows.
        /// </summary>
        private static bool IsLayoutPrompt(PowerPointTextBox textBox) => _writeLoss != null && IsLayoutShape(textBox)
            && (textBox.ShapePlaceholderType.HasValue || textBox.ShapePlaceholderIndex.HasValue);

        private static LegacyPptWriterTextBoxContent BuildEmptyTextBoxContent(PowerPointTextBox textBox,
            LegacyPptWriterFontCatalog fonts) {
            OfficeXmlNode shape = Copy(textBox.XmlElement);
            OfficeXmlNode body = shape.Child(P, "txBody");
            foreach (OfficeXmlNode child in body.Children().ToList()) child.Remove();
            body.Append(body.CreateElement(A, "bodyPr"));
            body.Append(body.CreateElement(A, "p"));
            if (!TryBuildTextBoxContent(shape, textBox, fonts, LegacyPptWriterPictureBulletCatalog.Empty,
                    out LegacyPptWriterTextBoxContent? content, out string? reason)) throw new NotSupportedException(reason);
            return content!;
        }

        private static OfficeXmlNode CopySimplifiedTextShape(PowerPointTextBox textBox,
            LegacyPptWriterFontCatalog fonts, ref LegacyPptWriterPictureBulletCatalog pictureBullets) {
            OfficeXmlNode source = ResolveShapeForWrite(pictureBullets.View, textBox);
            OfficeXmlNode shape = Copy(source);
            pictureBullets = pictureBullets.WithCopy(source, shape);
            OfficeXmlNode body = shape.Child(P, "txBody");
            OfficeXmlNode bodyProperties = body.Child(A, "bodyPr");
            if (bodyProperties.IsNone) return shape;
            foreach (OfficeXmlNode child in body.Children().ToList()) {
                if (!child.Is(A, "bodyPr") && !child.Is(A, "lstStyle") && !child.Is(A, "p")) child.Remove();
            }
            List<OfficeXmlNode> paragraphs = body.Children(A, "p").ToList();
            AddParagraphMarks(paragraphs);
            OfficeXmlNode autofit = PowerPointEffectiveRunStyleResolver.ResolveAutoFit(textBox, out bool inheritedAutofit);
            if (autofit.Is(A, "normAutofit")) WriteShrunkTextSizes(textBox, paragraphs, autofit, inheritedAutofit);
            foreach (OfficeXmlNode paragraph in paragraphs) {
                MoveListDefaultsToParagraph(paragraph, body.Child(A, "lstStyle"), ref pictureBullets);
            }
            MovePlaceholderDefaults(paragraphs, PlaceholderTextStyles(textBox), ref pictureBullets);
            OfficeXmlNode listStyle = body.Child(A, "lstStyle");
            foreach (OfficeXmlNode level in listStyle.Children().ToList()) level.Remove();
            SimplifyBodyProperties(bodyProperties);

            SimplifyParagraphs(paragraphs, textBox, fonts, color =>
                PowerPointEffectiveRunStyleResolver.ResolveTextColorElementForExport(color, textBox) is OfficeColor own ? ShowOpaque(own, textBox) : null);
            return shape;
        }

        // Binary text has no transparency, so transparent letters get the color they show over the fill of their shape or the slide.
        private static OfficeColor ShowOpaque(OfficeColor color, PowerPointTextBox textBox) {
            if (color.A == byte.MaxValue || Backdrop() is not OfficeColor behind) return color;
            double share = color.A / 255D;
            return OfficeColor.FromRgb(Mix(color.R, behind.R), Mix(color.G, behind.G), Mix(color.B, behind.B));

            byte Mix(byte own, byte other) => (byte)Math.Round(own * share + other * (1D - share));

            OfficeColor? Backdrop() {
                if (textBox.FillForExport(out _, out _, out _) is { IsNone: false } fill && !fill.Is(A, "noFill")) {
                    return textBox.ResolveFillColorForExport() is OfficeColor { A: byte.MaxValue } solid && (textBox.FillOpacity ?? 1D) >= 1D ? solid : null;
                }
                return textBox.OwnerSlide?.GetBackgroundColors() is { Kind: PowerPointSlideBackgroundKind.SolidColor, Color: { A: byte.MaxValue } background } ? background : null;
            }
        }

        // The paragraph mark sets the height of an empty line, so it needs the defaults as much as a run does.
        private static void AddParagraphMarks(IEnumerable<OfficeXmlNode> paragraphs) {
            foreach (OfficeXmlNode paragraph in paragraphs) {
                if (paragraph.Child(A, "endParaRPr").IsNone) paragraph.Append(paragraph.CreateElement(A, "endParaRPr"));
            }
        }

        private static void SimplifyParagraphs(IReadOnlyList<OfficeXmlNode> paragraphs, PowerPointTextBox? textBox,
            LegacyPptWriterFontCatalog fonts, Func<OfficeXmlNode, OfficeColor?> resolveColor) {
            ShareIndentPairs(paragraphs, textBox);
            var ruler = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode paragraph in paragraphs) {
                foreach (OfficeXmlNode item in paragraph.Children().ToList()) {
                    OfficeXmlNode child = item;
                    if (child.Is(A, "fld") && !IsWritableField(child)) child = ReplaceFieldWithItsText(child);
                    if (child.Is(A, "r") || child.Is(A, "br") || child.Is(A, "fld")) {
                        SimplifyRunProperties(child.Child(A, "rPr"), fonts, resolveColor);
                        OfficeXmlNode fieldParagraph = child.Child(A, "pPr");
                        if (fieldParagraph.Exists) fieldParagraph.Remove();
                    } else if (child.Is(A, "endParaRPr")) {
                        SimplifyRunProperties(child, fonts, resolveColor);
                    } else if (!child.Is(A, "pPr")) {
                        child.Remove();
                    }
                }
                SimplifyParagraph(paragraph.Child(A, "pPr"), fonts, resolveColor, ruler);
            }
        }

        private static bool IsWritableField(OfficeXmlNode field) =>
            TryBuildTextFieldRecord(field.Attribute("type") ?? string.Empty, 0, out _, out _);

        // A field of a kind the format does not know keeps the text it shows.
        private static OfficeXmlNode ReplaceFieldWithItsText(OfficeXmlNode field) {
            OfficeXmlNode run = field.Parent.InsertBefore(field.CreateElement(A, "r"), field);
            foreach (string name in new[] { "rPr", "t" }) {
                if (field.Child(A, name) is { IsNone: false } part) run.Append(Copy(part));
            }
            if (run.Child(A, "t").IsNone) run.AppendNew(A, "t");
            field.Remove();
            return run;
        }

        /// <summary>A copy of the text frame properties the format can hold, or none when the shape has no text.</summary>
        private static IReadOnlyList<LegacyPptWriterFoptProperty> ReadTextFrameOmittingLoss(PowerPointTextBox textBox) {
            OfficeXmlNode shape = Copy(textBox.XmlElement);
            AddPlaceholderTextFrame(shape, textBox);
            OfficeXmlNode bodyProperties = shape.Child(P, "txBody").Child(A, "bodyPr");
            if (bodyProperties.Exists) SimplifyBodyProperties(bodyProperties);
            return TryReadTextFrameForWrite(shape, out IReadOnlyList<LegacyPptWriterFoptProperty> frame, out _)
                ? frame : Array.Empty<LegacyPptWriterFoptProperty>();
        }

        /// <summary>A copy of a master text style with the levels and properties the format has.</summary>
        private static OfficeXmlNode CopySimplifiedMasterTextStyle(LegacyPptWriterTextStyleSource source, OfficeXmlNode style,
            LegacyPptWriterFontCatalog fonts, ref LegacyPptWriterPictureBulletCatalog pictureBullets) {
            OfficeXmlNode copy = Copy(style);
            pictureBullets = pictureBullets.WithCopy(style, copy);
            foreach (string name in AttributeLocalNames(copy).ToList()) copy.RemoveAttribute(name);
            PowerPointThemeScope scope = source.Presentation == null ? default
                : PowerPointThemeScope.For(PowerPointPartRef.Package(source.Presentation, source.PartName));
            Func<OfficeXmlNode, OfficeColor?> resolveColor = color =>
                OfficeOpenXmlThemeColorResolver.ResolveColor(color, scope.ColorScheme, colorMap: scope.ColorMap);
            var levels = new HashSet<int>();
            foreach (OfficeXmlNode level in copy.Children().ToList()) {
                int index = GetMasterTextStyleLevel(level);
                if (index < 0 || !levels.Add(index)) {
                    level.Remove();
                    continue;
                }
                KeepWritable(level, node => TryWriteParagraphException(Stream.Null, node, fonts, out _, allowAutoNumbering: true),
                    resolveColor);
                UseOneLetterColor(level.Child(A, "defRPr"), resolveColor);
                KeepWritable(level.Child(A, "defRPr"), node => TryWriteCharacterException(Stream.Null, node, fonts, out _),
                    resolveColor);
            }
            return copy;
        }

        private static OfficeXmlNode Copy(OfficeXmlNode source) {
            OfficeXmlTree tree = OfficeXmlTree.CopyElement(source.Tree!, source.Node);
            return new OfficeXmlNode(tree, tree.Root);
        }

        private static void SimplifyRunProperties(OfficeXmlNode properties, LegacyPptWriterFontCatalog fonts,
            Func<OfficeXmlNode, OfficeColor?> resolveColor) {
            UseOneLetterColor(properties, resolveColor);
            KeepWritable(properties, node => TryWriteCharacterException(Stream.Null, node, fonts, out _, excludeMetadata: true)
                && TryReadTextSpecialInfo(node, out _, out _), resolveColor);
        }

        // Letters with a gradient get its average color, those with a pattern its foreground, and those with only an outline the color of that.
        private static void UseOneLetterColor(OfficeXmlNode properties, Func<OfficeXmlNode, OfficeColor?> resolveColor) {
            if (properties.IsNone || properties.Child(A, "solidFill").Exists) return;
            OfficeXmlNode fill = properties.Children().ToList().FirstOrDefault(static child => child.Is(A, "gradFill") || child.Is(A, "pattFill") || child.Is(A, "noFill"));
            if (fill.IsNone) return;
            OfficeXmlNode line = properties.Child(A, "ln");
            if ((fill.Is(A, "noFill") ? ColorOf(line.Child(A, "solidFill")) ?? ColorOf(line.Child(A, "gradFill")) ?? ColorOf(line.Child(A, "pattFill")) : ColorOf(fill)) is not OfficeColor color) return;
            properties.InsertBefore(properties.CreateElement(A, "solidFill"), fill).AppendNew(A, "srgbClr").SetAttribute("val", color.ToRgbHex());
            fill.Remove();

            OfficeColor? ColorOf(OfficeXmlNode paint) => paint.IsNone ? null
                : paint.Is(A, "gradFill") ? ReadAverageColor(paint, resolveColor)
                : resolveColor(paint.Is(A, "pattFill") ? paint.Child(A, "fgClr") : paint);
        }

        // Gives all paragraphs of a level the margin and indent of the first one that states any, in whole master units.
        private static void ShareIndentPairs(IReadOnlyList<OfficeXmlNode> paragraphs, PowerPointTextBox? textBox) {
            foreach (IGrouping<int, OfficeXmlNode> level in paragraphs.GroupBy(paragraph =>
                         Math.Min(4, Math.Max(0, paragraph.Child(A, "pPr").Int("lvl") ?? 0))).ToList()) {
                OfficeXmlNode first = level.Select(paragraph => paragraph.Child(A, "pPr")).FirstOrDefault(StatesIndent);
                if (first.IsNone) continue;
                (int margin, int indent) = ResolveIndentPair(first, textBox, level.Key);
                // The margin, the indent and their sum each have to fit the field that holds them.
                int marginUnits = ToMasterUnits(margin, short.MinValue, short.MaxValue);
                int left = ToEmus(marginUnits);
                int relative = ToEmus(ToMasterUnits((long)margin + indent, short.MinValue + Math.Max(0, marginUnits),
                    short.MaxValue + Math.Min(0, marginUnits)) - marginUnits);
                foreach (OfficeXmlNode paragraph in level) {
                    OfficeXmlNode properties = paragraph.Child(A, "pPr");
                    if (properties.IsNone) properties = paragraph.InsertBefore(paragraph.CreateElement(A, "pPr"), paragraph.FirstChild);
                    properties.SetInt32Attribute("marL", left);
                    properties.SetInt32Attribute("indent", relative);
                }
            }
        }

        private static int ToMasterUnits(long emus, int minimum, int maximum) =>
            (int)Math.Min(maximum, Math.Max(minimum, Math.Round(emus / 1587.5D, MidpointRounding.AwayFromZero)));

        private static int ToEmus(int masterUnits) => (int)Math.Round(masterUnits * 1587.5D, MidpointRounding.AwayFromZero);

        private static void SimplifyParagraph(OfficeXmlNode properties, LegacyPptWriterFontCatalog fonts,
            Func<OfficeXmlNode, OfficeColor?> resolveColor, Dictionary<string, string> ruler) {
            if (properties.IsNone) return;
            int level = Math.Min(4, Math.Max(0, properties.Int("lvl") ?? 0));
            if (properties.Attribute("lvl") != null) properties.SetInt32Attribute("lvl", level);
            KeepWritable(properties, node =>
                TryWriteParagraphException(Stream.Null, node, fonts, out _, allowAutoNumbering: true, excludeRuler: true)
                && TryBuildTextRulerRecord(new[] { ParagraphOf(node) }, textBox: null, out _, out _), resolveColor);
            // One ruler serves the whole text, so the first paragraph that sets a value decides it.
            string? defaultTab = properties.Attribute("defTabSz");
            if (defaultTab != null && !KeepsRulerValue(ruler, "defTabSz", defaultTab)) properties.RemoveAttribute("defTabSz");
            OfficeXmlNode tabs = properties.Child(A, "tabLst");
            if (tabs.Exists && !KeepsRulerValue(ruler, "tabLst", string.Join(";", tabs.Children(A, "tab").ToList()
                    .Select(tab => tab.Attribute("pos") + tab.Attribute("algn"))))) tabs.Remove();
        }

        private static bool KeepsRulerValue(Dictionary<string, string> ruler, string key, string value) {
            if (ruler.TryGetValue(key, out string? first)) return first == value;
            ruler.Add(key, value);
            return true;
        }

        private static OfficeXmlNode ParagraphOf(OfficeXmlNode properties) {
            if (properties.Parent.Is(A, "p")) return properties.Parent;
            OfficeXmlTree tree = OfficeXmlTree.Create(properties.Tree!.Namespaces, A, "p", 8);
            var paragraph = new OfficeXmlNode(tree, tree.Root);
            paragraph.Append(properties);
            return paragraph;
        }

        private static void SimplifyBodyProperties(OfficeXmlNode properties) {
            OfficeXmlNode shape = properties.Parent.Parent;
            OfficeXmlNode autofit = properties.Child(A, "normAutofit");
            if (autofit.Exists) {
                autofit.Remove();
                properties.Append(properties.CreateElement(A, "noAutofit"));
            }
            foreach (string name in AttributeLocalNames(properties).ToList()) {
                if (TryReadTextFrameForWrite(shape, out _, out _)) return;
                string value = properties.Attribute(name)!;
                properties.RemoveAttribute(name);
                if (IsTextFrameAttribute(name) && CanWriteAlone(name, value)) properties.SetAttribute(name, value);
            }
            foreach (OfficeXmlNode child in properties.Children().ToList()) {
                if (!child.Is(A, "noAutofit") && !child.Is(A, "spAutoFit")) child.Remove();
            }

            bool CanWriteAlone(string name, string value) {
                OfficeXmlNode probe = Copy(shape);
                OfficeXmlNode probed = probe.Child(P, "txBody").Child(A, "bodyPr");
                foreach (string other in AttributeLocalNames(probed).ToList()) probed.RemoveAttribute(other);
                foreach (OfficeXmlNode child in probed.Children().ToList()) child.Remove();
                probed.SetAttribute(name, value);
                return TryReadTextFrameForWrite(probe, out _, out _);
            }
        }

        /// <summary>
        /// Gives each run the size that shrinking the text on overflow shows now, and each paragraph its reduced line
        /// spacing, as the format has no setting that keeps shrinking.
        /// </summary>
        private static void WriteShrunkTextSizes(PowerPointTextBox textBox, IReadOnlyList<OfficeXmlNode> copies,
            OfficeXmlNode autofit, bool inherited) {
            PowerPointTextAutoFitOptions options = PowerPointTextAutoFitOptions.FromOpenXmlValues(
                autofit.Int("fontScale"), autofit.Int("lnSpcReduction"));
            // Text whose own setting has no stored size yet shows at the size that fits.
            double reduction = options.LineSpaceReductionPercent ?? 0D;
            double scale = (options.FontScalePercent ?? 100D) / 100D;
            if (!inherited && options.FontScalePercent == null) {
                (double Scale, double Reduction) shrink = PowerPointSlideImageRenderer.MeasureShrink(textBox, reduction / 100D, out bool fits);
                // The sizes written here are final, so text that no size makes fit stays readable.
                if (fits) (scale, reduction) = (shrink.Scale, shrink.Reduction * 100D);
            }
            if (scale >= 1D && reduction <= 0D) return;
            OfficeXmlNode listStyle = PowerPointEffectiveRunStyleResolver.TextBoxListStyle(textBox);
            OfficeXmlNode masterStyle = PowerPointEffectiveRunStyleResolver.TextBoxMasterStyle(textBox);
            IReadOnlyList<PowerPointParagraph> paragraphs = textBox.Paragraphs;
            for (int index = 0; index < copies.Count && index < paragraphs.Count; index++) {
                PowerPointParagraph paragraph = paragraphs[index];
                OfficeXmlNode copy = copies[index];
                if (scale < 1D) {
                    double? mark = PowerPointEffectiveRunStyleResolver.ResolveParagraph(paragraph, listStyle, masterStyle).FontSizePoints;
                    IReadOnlyList<PowerPointParagraphInline> inlines = paragraph.InlineNodes;
                    int inline = 0;
                    foreach (OfficeXmlNode child in copy.Children().ToList()) {
                        if (child.Is(A, "endParaRPr")) {
                            SetScaledSize(child, mark, scale);
                        } else if (child.Is(A, "r") || child.Is(A, "br") || child.Is(A, "fld")) {
                            PowerPointTextRun? run = inline < inlines.Count ? inlines[inline].Run : null;
                            inline++;
                            // A line break is not a run, but it can have a size of its own.
                            double? size = run == null ? child.Child(A, "rPr").Int("sz") / 100D ?? mark
                                : PowerPointEffectiveRunStyleResolver.Resolve(run, paragraph, listStyle, masterStyle).FontSizePoints;
                            OfficeXmlNode properties = child.Child(A, "rPr");
                            if (properties.IsNone) properties = child.InsertBefore(child.CreateElement(A, "rPr"), child.FirstChild);
                            SetScaledSize(properties, size, scale);
                        }
                    }
                }
                PowerPointEffectiveParagraphStyle style =
                    PowerPointEffectiveRunStyleResolver.ResolveParagraphFormatting(paragraph, textBox);
                if (reduction <= 0D || style.ExactLineSpacingPoints.HasValue) continue;
                OfficeXmlNode paragraphProperties = copy.Child(A, "pPr");
                if (paragraphProperties.IsNone) {
                    paragraphProperties = copy.InsertBefore(copy.CreateElement(A, "pPr"), copy.FirstChild);
                }
                double percent = style.LineHeightFactor / PowerPointEffectiveParagraphStyle.SingleLineFactor * 100D - reduction;
                OfficeXmlNode spacing = paragraphProperties.Child(A, "lnSpc");
                if (spacing.Exists) spacing.Remove();
                spacing = paragraphProperties.InsertBefore(paragraphProperties.CreateElement(A, "lnSpc"), paragraphProperties.FirstChild);
                OfficeXmlNode value = spacing.Append(spacing.CreateElement(A, "spcPct"));
                value.SetInt32Attribute("val", (int)Math.Round(Math.Max(1D, percent)) * 1000);
            }
        }

        private static void SetScaledSize(OfficeXmlNode properties, double? points, double scale) {
            // Text without a size anywhere is 18 points.
            double size = Math.Max(1D, Math.Round((points ?? 18D) * scale, MidpointRounding.AwayFromZero));
            properties.SetInt32Attribute("sz", (int)size * 100);
        }

        /// <summary>
        /// Moves what the shape's list style and the paragraph's own defaults say about this paragraph onto the
        /// paragraph and its runs, as binary text has neither.
        /// </summary>
        private static void MoveListDefaultsToParagraph(OfficeXmlNode paragraph, OfficeXmlNode listStyle,
            ref LegacyPptWriterPictureBulletCatalog pictureBullets) {
            OfficeXmlNode properties = paragraph.Child(A, "pPr");
            int level = properties.IsNone ? 0 : Math.Min(8, Math.Max(0, properties.Int("lvl") ?? 0));
            var defaults = new List<OfficeXmlNode>(3) { properties.Child(A, "defRPr") };
            foreach (string name in new[] { "lvl" + (level + 1).ToString(CultureInfo.InvariantCulture) + "pPr", "defPPr" }) {
                OfficeXmlNode source = listStyle.Child(A, name);
                if (source.IsNone) continue;
                defaults.Add(source.Child(A, "defRPr"));
                if (properties.IsNone) properties = paragraph.InsertBefore(paragraph.CreateElement(A, "pPr"), paragraph.FirstChild);
                bool hasPictureBullet = properties.Child(A, "buBlip").Exists;
                AddMissingProperties(properties, source);
                if (!hasPictureBullet && properties.Child(A, "buBlip").Exists) {
                    pictureBullets = pictureBullets.WithCopy(source, properties);
                }
            }
            defaults.RemoveAll(item => item.IsNone);
            foreach (OfficeXmlNode child in paragraph.Children().ToList()) {
                bool isMark = child.Is(A, "endParaRPr");
                if (defaults.Count == 0 || !isMark && !child.Is(A, "r") && !child.Is(A, "br") && !child.Is(A, "fld")) continue;
                OfficeXmlNode run = isMark ? child : child.Child(A, "rPr");
                if (run.IsNone) run = child.InsertBefore(child.CreateElement(A, "rPr"), child.FirstChild);
                foreach (OfficeXmlNode source in defaults) AddMissingProperties(run, source);
            }
            OfficeXmlNode paragraphDefaults = properties.Child(A, "defRPr");
            if (paragraphDefaults.Exists) paragraphDefaults.Remove();
        }

        private static readonly string[][] ExclusiveTextProperties = {
            new[] { "buNone", "buChar", "buAutoNum", "buBlip" }, new[] { "buFont", "buFontTx" }, new[] { "buClr", "buClrTx" },
            new[] { "buSzPct", "buSzPts", "buSzTx" },
            new[] { "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill" }
        };

        private static void AddMissingProperties(OfficeXmlNode target, OfficeXmlNode source) {
            foreach (OfficeXmlAttribute attribute in source.Attributes()) {
                if (attribute.NamespaceUri.Length == 0 && target.Attribute(attribute.LocalName) == null) {
                    target.SetAttribute(attribute.LocalName, attribute.Value);
                }
            }
            foreach (OfficeXmlNode child in source.Children().ToList()) {
                if (child.NamespaceId != A || child.Is(A, "defRPr") || child.Is(A, "extLst")) continue;
                string[] alternatives = ExclusiveTextProperties.FirstOrDefault(names => names.Contains(child.LocalName))
                    ?? new[] { child.LocalName };
                if (alternatives.All(name => target.Child(A, name).IsNone)) target.Append(Copy(child));
            }
        }

        /// <summary>
        /// Keeps the attributes and children of a property element that <paramref name="canWrite"/> accepts, replaces the
        /// others with the closest value it does accept, and removes the ones that have none.
        /// </summary>
        private static void KeepWritable(OfficeXmlNode properties, Func<OfficeXmlNode, bool> canWrite,
            Func<OfficeXmlNode, OfficeColor?> resolveColor) {
            if (properties.IsNone || canWrite(properties)) return;
            foreach (string name in AttributeLocalNames(properties).ToList()) {
                string value = properties.Attribute(name) ?? string.Empty;
                if (name == "lvl" || CanWriteAttribute(value)) continue;
                string? closest = ClosestTextAttribute(name, value);
                if (closest != null && CanWriteAttribute(closest)) properties.SetAttribute(name, closest);
                else properties.RemoveAttribute(name);

                bool CanWriteAttribute(string candidate) {
                    OfficeXmlNode probe = EmptyLike(properties);
                    probe.SetAttribute(name, candidate);
                    return canWrite(probe);
                }
            }
            var names = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode child in properties.Children().ToList()) {
                if (child.Is(A, "defRPr")) continue;
                if (IsHyperlinkChild(child) && CanWriteChild()) continue;
                if (!names.Add(child.LocalName)) {
                    child.Remove();
                    continue;
                }
                if (CanWriteChild()) continue;
                UseClosestTextChild(child, resolveColor);
                if (!CanWriteChild()) child.Remove();

                bool CanWriteChild() {
                    OfficeXmlNode probe = EmptyLike(properties);
                    probe.Append(Copy(child));
                    return canWrite(probe);
                }
            }
            // What is left is each writable on its own, but two of them may exclude each other.
            foreach (string name in AttributeLocalNames(properties).ToList()) {
                if (canWrite(properties)) return;
                if (name != "lvl") properties.RemoveAttribute(name);
            }
            foreach (OfficeXmlNode child in properties.Children().ToList()) {
                if (canWrite(properties)) return;
                if (!child.Is(A, "defRPr")) child.Remove();
            }
        }

        private static OfficeXmlNode EmptyLike(OfficeXmlNode properties) {
            OfficeXmlTree tree = OfficeXmlTree.Create(properties.Tree!.Namespaces, A, properties.LocalName, 8);
            return new OfficeXmlNode(tree, tree.Root);
        }

        private static string? ClosestTextAttribute(string name, string value) {
            if (name == "u") return "sng";
            if (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int number)) return null;
            return name switch {
                "sz" => RoundTo(number, 100, 100, 400000),
                "baseline" => RoundTo(number, 1000, -100000, 100000),
                "marL" or "indent" or "defTabSz" => ToMasterUnits(number),
                _ => null
            };
        }

        private static string RoundTo(int value, int step, int minimum, int maximum) =>
            Math.Min(maximum, Math.Max(minimum, (int)Math.Round(value / (double)step, MidpointRounding.AwayFromZero) * step))
                .ToString(CultureInfo.InvariantCulture);

        private static string ToMasterUnits(int emus) =>
            ((long)Math.Round(Math.Round(emus / 1587.5D, MidpointRounding.AwayFromZero) * 1587.5D, MidpointRounding.AwayFromZero))
                .ToString(CultureInfo.InvariantCulture);

        private static void UseClosestTextChild(OfficeXmlNode child, Func<OfficeXmlNode, OfficeColor?> resolveColor) {
            if (child.NamespaceId != A) return;
            switch (child.LocalName) {
                case "solidFill":
                case "buClr":
                    if (resolveColor(child) is not OfficeColor color) return;
                    foreach (OfficeXmlNode choice in child.Children().ToList()) choice.Remove();
                    child.Append(child.CreateElement(A, "srgbClr")).SetAttribute("val", color.ToRgbHex());
                    return;
                case "lnSpc":
                case "spcBef":
                case "spcAft":
                    OfficeXmlNode percent = child.Child(A, "spcPct"), points = child.Child(A, "spcPts");
                    if (percent.Int("val") is int percentage) percent.SetAttribute("val", RoundTo(percentage, 1000, 0, 13200000));
                    // The field counts eighths of a point.
                    if (points.Int("val") is int hundredths) {
                        points.SetInt32Attribute("val", (int)Math.Round(Math.Max(1D, Math.Round(hundredths / 12.5D,
                            MidpointRounding.AwayFromZero)) * 12.5D, MidpointRounding.AwayFromZero));
                    }
                    return;
                case "buSzPct":
                    if (child.Int("val") is int size) child.SetAttribute("val", RoundTo(size, 1000, 25000, 400000));
                    return;
                case "buSzPts":
                    if (child.Int("val") is int pointSize) child.SetAttribute("val", RoundTo(pointSize, 100, 100, 400000));
                    return;
                case "buChar":
                    child.SetAttribute("char", "\u2022");
                    return;
                case "tabLst":
                    foreach (OfficeXmlNode tab in child.Children().ToList()) {
                        if (tab.Int("pos") is int position) tab.SetAttribute("pos", ToMasterUnits(position));
                        if (!TryMapTabAlignment(tab.Attribute("algn"), out _)) tab.SetAttribute("algn", "l");
                    }
                    return;
            }
        }
    }
}
