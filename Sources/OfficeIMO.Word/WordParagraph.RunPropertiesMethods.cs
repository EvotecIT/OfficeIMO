using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;

namespace OfficeIMO.Word {
    // Offers methods to modify run properties.
    public partial class WordParagraph {
        /// <summary>
        /// Sets the <see cref="WordParagraph.Bold"/> property.
        /// </summary>
        /// <param name="isBold">Whether the text should be bold.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetBold(bool isBold = true) {
            this.Bold = isBold;
            return this;
        }
        /// <summary>
        /// Sets the <see cref="WordParagraph.Italic"/> property.
        /// </summary>
        /// <param name="isItalic">Whether the text should be italic.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetItalic(bool isItalic = true) {
            this.Italic = isItalic;
            return this;
        }
        /// <summary>
        /// Sets the underline style for the text.
        /// </summary>
        /// <param name="underline">Underline style.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetUnderline(WordUnderlineStyle underline) {
            this.Underline = underline;
            return this;
        }
        /// <summary>
        /// Sets the character spacing for the text.
        /// </summary>
        /// <param name="spacing">Signed character spacing, or null to remove the local value.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetSpacing(OfficeLength? spacing) {
            this.Spacing = spacing;
            return this;
        }
        /// <summary>
        /// Enables or disables single strikethrough on the text.
        /// </summary>
        /// <param name="strikethrough">Whether the text should be struck through.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetStrikethrough(bool strikethrough = true) {
            this.Strikethrough = strikethrough;
            return this;
        }
        /// <summary>
        /// Enables or disables double strikethrough on the text.
        /// </summary>
        /// <param name="doubleStrikethrough">Whether the text should be double struck.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetDoubleStrikethrough(bool doubleStrikethrough = true) {
            this.DoubleStrikethrough = doubleStrikethrough;
            return this;
        }

        /// <summary>
        /// Enables or disables outline effect on the text.
        /// </summary>
        /// <param name="isOutline">Whether the text should be outlined.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetOutline(bool isOutline = true) {
            this.Outline = isOutline;
            return this;
        }

        /// <summary>
        /// Enables or disables shadow effect on the text.
        /// </summary>
        /// <param name="isShadow">Whether the text should have a shadow.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetShadow(bool isShadow = true) {
            this.Shadow = isShadow;
            return this;
        }

        /// <summary>
        /// Enables or disables emboss effect on the text.
        /// </summary>
        /// <param name="isEmboss">Whether the text should be embossed.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetEmboss(bool isEmboss = true) {
            this.Emboss = isEmboss;
            return this;
        }

        /// <summary>
        /// Enables or disables small caps formatting on the text.
        /// </summary>
        /// <param name="isSmallCaps">Whether the text should use small caps.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetSmallCaps(bool isSmallCaps = true) {
            this.CapsStyle = isSmallCaps ? WordCapsStyle.SmallCaps : WordCapsStyle.None;
            return this;
        }
        /// <summary>
        /// Sets the font size for the text.
        /// </summary>
        /// <param name="fontSize">Font size in points.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetFontSize(global::OfficeIMO.OfficeLength fontSize) {
            this.FontSize = fontSize;
            return this;
        }
        /// <summary>
        /// Sets the font family for the text.
        /// </summary>
        /// <param name="fontFamily">Name of the font family.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetFontFamily(string fontFamily) {
            this.FontFamily = fontFamily;
            return this;
        }
        /// <summary>
        /// Sets the language for the text run.
        /// </summary>
        /// <param name="language">Language tag, such as <c>en-US</c> or <c>pl-PL</c>.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetLanguage(string language) {
            this.Language = language;
            return this;
        }
        /// <summary>
        /// Sets the text color using <see cref="OfficeIMO.OfficeColor"/>.
        /// </summary>
        /// <param name="color">The color to apply.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetColor(OfficeIMO.OfficeColor color) {
            this.Color = color;
            return this;
        }
        /// <summary>
        /// Sets the paragraph alignment.
        /// </summary>
        /// <param name="alignment">Alignment value.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetAlignment(WordParagraphAlignment alignment) {
            this.ParagraphAlignment = alignment;
            return this;
        }

        /// <summary>
        /// Sets the highlight color for the text.
        /// </summary>
        /// <param name="highlight">Highlight color.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetHighlight(WordHighlightColor highlight) {
            this.Highlight = highlight;
            return this;
        }
        /// <summary>
        /// Sets the capitalization style for the text.
        /// </summary>
        /// <param name="capsStyle">Capitalization style.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetCapsStyle(WordCapsStyle capsStyle) {
            this.CapsStyle = capsStyle;
            return this;
        }
        /// <summary>
        /// Sets the paragraph text.
        /// </summary>
        /// <param name="text">The text content.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetText(string text) {
            this.Text = text;
            return this;
        }

        /// <summary>
        /// Changes the stored run text casing while preserving run formatting.
        /// </summary>
        /// <param name="textCase">Casing transformation to apply.</param>
        /// <param name="culture">Culture used for casing. The current culture is used when omitted.</param>
        /// <returns>The current paragraph instance.</returns>
        public WordParagraph TransformTextCase(OfficeIMO.Drawing.OfficeTextCase textCase, CultureInfo? culture = null) {
            WordEquation? equation = Equation;
            if (equation?.Representation == WordEquationRepresentation.Omml) {
                equation.TransformMathText(textCase, culture);
                return this;
            }

            var segmentNodes = new List<OfficeXmlNode>();
            var segments = new List<string>();
            foreach (OfficeXmlNode root in GetTextCaseTransformationRoots()) {
                foreach (OfficeXmlNode element in WordFieldInventory.EnumerateFieldContent(root)) {
                    if (element.NamespaceId != W) continue;
                    switch (element.LocalName) {
                        case "t":
                            segmentNodes.Add(element);
                            segments.Add(element.InnerText);
                            break;
                        case "tab":
                            segmentNodes.Add(default);
                            segments.Add("\t");
                            break;
                        case "br":
                            segmentNodes.Add(default);
                            segments.Add(element.WAttr("type") is null or "textWrapping" ? "\n" : "\u2028");
                            break;
                        case "cr":
                            segmentNodes.Add(default);
                            segments.Add("\n");
                            break;
                    }
                }
            }
            if (segmentNodes.Any(node => !node.IsNone)) {
                IReadOnlyList<string> transformed = OfficeIMO.Drawing.OfficeTextCaseTransformer.ApplySegments(segments, textCase, culture);
                for (int index = 0; index < segmentNodes.Count; index++) {
                    OfficeXmlNode node = segmentNodes[index];
                    if (!node.IsNone) node.SetInnerText(transformed[index]);
                }
                MarkInlineEdit(ParagraphNode);
                return this;
            }
            Text = OfficeIMO.Drawing.OfficeTextCaseTransformer.Apply(Text, textCase, culture);
            return this;
        }

        private IReadOnlyList<OfficeXmlNode> GetTextCaseTransformationRoots() {
            if (InlineRunNode is { IsNone: false } run) return new[] { run };
            if (InlineControl.WChild("sdtContent") is { IsNone: false } control) return new[] { control };
            if (InlineHyperlinkNode is { IsNone: false } hyperlink) return new[] { hyperlink };
            if (Field?.CurrentNodes() is { } field) {
                if (!field.SimpleField.IsNone) return new[] { field.SimpleField };
                return GetComplexFieldResultRunNodes(field.Runs);
            }
            return Array.Empty<OfficeXmlNode>();
        }

        /// <summary>
        /// Sets the paragraph style.
        /// </summary>
        /// <param name="style">The style to apply.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetStyle(WordParagraphStyles style) {
            this.Style = style;
            return this;
        }


        /// <summary>
        /// Sets the paragraph style by identifier.
        /// </summary>
        /// <param name="styleId">The style identifier.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetStyleId(string styleId) {
            if (!string.IsNullOrEmpty(styleId)) {
                if (_document != null) styleId = WordInlineStyles.Use(_document, styleId);
                EditParagraphProperties().GetOrAddChild(W, "pStyle", WPPrView.Order).SetAttribute(W, "val", styleId);
            }
            return this;
        }

        /// <summary>Applies a paragraph style defined in this paragraph's document.</summary>
        /// <param name="style">A paragraph style from <see cref="WordDocument.Styles"/>.</param>
        /// <returns>The current paragraph instance.</returns>
        /// <exception cref="ArgumentException">The style is not a paragraph style of this document.</exception>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetStyle(WordStyle style) {
            RequireOwnStyle(style, WordStyleType.Paragraph);
            return SetStyleId(style.StyleId);
        }

        /// <summary>Applies a character style defined in this paragraph's document to the run.</summary>
        /// <param name="style">A character style from <see cref="WordDocument.Styles"/>.</param>
        /// <returns>The current paragraph instance.</returns>
        /// <exception cref="ArgumentException">The style is not a character style of this document.</exception>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetCharacterStyle(WordStyle style) {
            RequireOwnStyle(style, WordStyleType.Character);
            return SetCharacterStyleId(style.StyleId);
        }

        private void RequireOwnStyle(WordStyle style, WordStyleType type) {
            ArgumentNullException.ThrowIfNull(style);
            if (!ReferenceEquals(style.Document, _document)) throw new ArgumentException("The style belongs to another document.", nameof(style));
            if (style.Type != type) throw new ArgumentException($"'{style.StyleId}' is a {style.Type.ToString().ToLowerInvariant()} style, not a {type.ToString().ToLowerInvariant()} style.", nameof(style));
        }

        /// <summary>
        /// Sets the character style for the run.
        /// </summary>
        /// <param name="style">Character style to apply.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetCharacterStyle(WordCharacterStyles style) {
            CharacterStyle = style;
            return this;
        }

        /// <summary>
        /// Sets the character style by identifier.
        /// </summary>
        /// <param name="styleId">The style identifier.</param>
        /// <returns>The current paragraph instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetCharacterStyleId(string styleId) {
            CharacterStyleId = styleId;
            return this;
        }

        /// <summary>
        /// Set the vertical text alignment
        /// </summary>
        /// <param name="verticalPositionValue"></param>
        /// <returns></returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetVerticalTextAlignment(WordVerticalTextPosition? verticalPositionValue) {
            VerticalTextAlignment = verticalPositionValue;
            return this;
        }

        /// <summary>
        /// Set the text as subscript
        /// </summary>
        /// <returns></returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetSubscript() {
            VerticalTextAlignment = WordVerticalTextPosition.Subscript;
            return this;
        }

        /// <summary>
        /// Set the text as superscript
        /// </summary>
        /// <returns></returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordParagraph SetSuperscript() {
            VerticalTextAlignment = WordVerticalTextPosition.Superscript;
            return this;
        }
    }
}
