using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        private static string GetParagraphFormatSignature(OfficeXmlNode paragraph, WordPartView? part, WordComparisonOptions options) {
            if (!options.CompareEffectiveFormatting) {
                return string.Empty;
            }

            WordPartView? mainPart = GetMainDocumentPart(part);
            ComparisonStyles styles = GetComparisonStyles(mainPart);
            EffectiveFormattingContext context = GetEffectiveFormattingContext(mainPart);
            var effectiveProperties = new List<OfficeXmlNode>();

            // Document defaults, table style, paragraph style, numbering level, direct formatting: as in Word, the level's
            // indentation and tabs win over the paragraph style's.
            MergePropertyChildren(effectiveProperties, styles.DocumentDefaults.Child(W, "pPrDefault").Child(W, "pPr"), IncludeEffectiveParagraphProperty);
            foreach (OfficeXmlNode tableProperties in TableStyleSources(paragraph, context, "pPr")) {
                MergePropertyChildren(effectiveProperties, tableProperties, IncludeEffectiveParagraphProperty);
            }
            MergeStyleProperties(effectiveProperties, styles, "paragraph", GetParagraphStyleId(paragraph), "pPr", IncludeEffectiveParagraphProperty, new HashSet<string>(StringComparer.Ordinal));
            OfficeXmlNode level = context.NumberingLevel(paragraph);
            MergePropertyChildren(effectiveProperties, level.Child(W, "pPr"), IncludeEffectiveParagraphProperty);
            MergePropertyChildren(effectiveProperties, paragraph.Child(W, "pPr"), IncludeEffectiveParagraphProperty);

            // The level's run properties format the number or bullet, not the paragraph's text.
            var markerProperties = new List<OfficeXmlNode>();
            MergePropertyChildren(markerProperties, level.Child(W, "rPr"), IncludeEffectiveRunProperty);

            return GetPropertySetSignature("pPr", context.ResolveThemeReferences(effectiveProperties)) +
                GetPropertySetSignature("numRPr", context.ResolveThemeReferences(markerProperties));
        }

        private static string GetEffectiveRunFormatSignature(OfficeXmlNode run, OfficeXmlNode paragraph, WordPartView? part, WordComparisonOptions options) {
            WordPartView? mainPart = GetMainDocumentPart(part);
            ComparisonStyles styles = GetComparisonStyles(mainPart);
            EffectiveFormattingContext context = GetEffectiveFormattingContext(mainPart);
            var effectiveProperties = new List<OfficeXmlNode>();

            // The Word cascade: document defaults, table style, paragraph style, character style, direct formatting.
            MergePropertyChildren(effectiveProperties, styles.DocumentDefaults.Child(W, "rPrDefault").Child(W, "rPr"), IncludeEffectiveRunProperty);
            foreach (OfficeXmlNode tableProperties in TableStyleSources(paragraph, context, "rPr")) {
                MergePropertyChildren(effectiveProperties, tableProperties, IncludeEffectiveRunProperty);
            }
            MergeStyleProperties(effectiveProperties, styles, "paragraph", GetParagraphStyleId(paragraph), "rPr", IncludeEffectiveRunProperty, new HashSet<string>(StringComparer.Ordinal));

            OfficeXmlNode runProperties = run.Child(W, "rPr");
            string runStyleId = ChildVal(runProperties, "rStyle") ?? string.Empty;
            MergeStyleProperties(effectiveProperties, styles, "character", runStyleId, "rPr", IncludeEffectiveRunProperty, new HashSet<string>(StringComparer.Ordinal));
            MergePropertyChildren(effectiveProperties, runProperties, element => IncludeEffectiveRunProperty(element, options));

            return GetPropertySetSignature("rPr", context.ResolveThemeReferences(effectiveProperties));
        }

        // Cell properties that are the cell's shape, width or revisions rather than its formatting.
        private static readonly HashSet<string> CellShapeProperties = new(StringComparer.Ordinal) {
            "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "cellIns", "cellDel", "cellMerge", "tcPrChange"
        };

        /// <summary>
        /// A cell's effective formatting (shading, borders, margins, alignment): the table style's whole-table and
        /// conditional cell properties, then the cell's own.
        /// </summary>
        private static string GetEffectiveCellFormatSignature(OfficeXmlNode cell, WordPartView? part, WordComparisonOptions options) =>
            options.CompareEffectiveFormatting ? GetEffectiveCellFormatSignature(cell, cell.Child(W, "tcPr"), part) : string.Empty;

        /// <summary>The effective formatting <paramref name="cell"/> would have with <paramref name="properties"/> as its own.</summary>
        private static string GetEffectiveCellFormatSignature(OfficeXmlNode cell, OfficeXmlNode properties, WordPartView? part) {
            EffectiveFormattingContext context = GetEffectiveFormattingContext(GetMainDocumentPart(part));
            var effectiveProperties = new List<OfficeXmlNode>();
            // The first paragraph places the cell in its table, also when it sits in a content control.
            OfficeXmlNode paragraph = CellParagraphs(cell).FirstOrDefault();
            if (!paragraph.IsNone) {
                foreach (OfficeXmlNode tableProperties in TableStyleSources(paragraph, context, "tcPr")) {
                    MergePropertyChildren(effectiveProperties, tableProperties, IncludeEffectiveCellProperty);
                }
            }
            MergePropertyChildren(effectiveProperties, properties, IncludeEffectiveCellProperty);
            return GetPropertySetSignature("tcPr", context.ResolveThemeReferences(effectiveProperties));
        }

        private static bool IncludeEffectiveCellProperty(OfficeXmlNode element) => !CellShapeProperties.Contains(element.LocalName);

        /// <summary>The table style's properties for a paragraph in a table cell, lowest precedence first.</summary>
        private static IEnumerable<OfficeXmlNode> TableStyleSources(OfficeXmlNode paragraph, EffectiveFormattingContext context, string propertiesName) =>
            context.StylesRoot.IsNone
                ? Enumerable.Empty<OfficeXmlNode>()
                : WordRunFormatting.EnumerateTableRunPropertySources(paragraph, context.StylesRoot, propertiesName).Reverse();

        private static string GetPropertySetSignature(string container, List<OfficeXmlNode> properties) {
            if (properties.Count == 0) {
                return string.Empty;
            }

            // Sources merge in cascade order, so the same set of properties can arrive in different orders: compare it by name.
            var builder = new StringBuilder(container).Append('>');
            foreach (OfficeXmlNode property in properties.OrderBy(property => property.NamespaceUri, StringComparer.Ordinal).ThenBy(property => property.LocalName, StringComparer.Ordinal)) {
                if (property.NamespaceId == W && PerEdgeProperties.Contains(property.LocalName)) {
                    builder.Append(property.LocalName).Append('{');
                    foreach (string edge in property.Children().ToList().Select(GetEdgeSignature).OrderBy(edge => edge, StringComparer.Ordinal)) builder.Append(edge);
                    builder.Append('}');
                } else {
                    builder.Append(GetElementSignature(property, property.Is(W, "sectPr") ? SectionSignatureRules.Instance : null));
                }
            }

            return builder.ToString();
        }

        /// <summary>
        /// Section properties without their header and footer references, which name parts by relationship id and are
        /// compared as their own stories, and without revision save ids.
        /// </summary>
        private sealed class SectionSignatureRules : SignatureRules {
            internal static readonly SectionSignatureRules Instance = new();

            internal override bool Skip(OfficeXmlNode element) => element.Is(W, "headerReference") || element.Is(W, "footerReference");

            internal override void Rewrite(OfficeXmlNode element, List<WordXmlAttribute> attributes) =>
                RemoveAll(attributes, attribute => attribute.NamespaceUri == WordprocessingNamespaceUri && attribute.LocalName.StartsWith("rsid", StringComparison.Ordinal));
        }

        private static void MergeStyleProperties(
            List<OfficeXmlNode> target,
            ComparisonStyles styles,
            string styleType,
            string styleId,
            string propertiesName,
            Func<OfficeXmlNode, bool> include,
            ISet<string> visitedStyleIds) {
            ComparisonStyle? style = FindStyle(styles, styleType, styleId);
            if (style == null || !visitedStyleIds.Add(style.StyleId ?? string.Empty)) {
                return;
            }

            string basedOnStyleId = style.BasedOn ?? string.Empty;
            if (basedOnStyleId.Length > 0) {
                MergeStyleProperties(target, styles, styleType, basedOnStyleId, propertiesName, include, visitedStyleIds);
            }

            MergePropertyChildren(target, style.Element.Child(W, propertiesName), include);
        }

        // The first style of exactly this type with the identifier, otherwise the type's default style.
        private static ComparisonStyle? FindStyle(ComparisonStyles styles, string typeName, string styleId) {
            ComparisonStyle? explicitStyle = string.IsNullOrEmpty(styleId) ? null : styles.Definitions.FirstOrDefault(style =>
                string.Equals(style.Type, typeName, StringComparison.Ordinal) &&
                string.Equals(style.StyleId, styleId, StringComparison.Ordinal));
            return explicitStyle ?? styles.Definitions.FirstOrDefault(style =>
                string.Equals(style.Type, typeName, StringComparison.Ordinal) && style.IsDefault);
        }

        private static void MergePropertyChildren(List<OfficeXmlNode> target, OfficeXmlNode source, Func<OfficeXmlNode, bool> include) {
            if (source.IsNone) {
                return;
            }

            for (OfficeXmlNode child = source.FirstChild; !child.IsNone; child = child.NextSibling) {
                if (!include(child)) {
                    continue;
                }

                string localName = child.LocalName;
                string namespaceUri = child.NamespaceUri;
                int index = target.FindIndex(existing =>
                    string.Equals(existing.LocalName, localName, StringComparison.Ordinal) &&
                    string.Equals(existing.NamespaceUri, namespaceUri, StringComparison.Ordinal));
                if (index < 0) {
                    target.Add(child);
                } else if (child.NamespaceId == W && PerEdgeProperties.Contains(localName)) {
                    target[index] = MergeEdges(target[index], child);
                } else if (child.NamespaceId == W && PerAttributeProperties.Contains(localName)) {
                    target[index] = MergeAttributes(target[index], child);
                } else {
                    target[index] = child;
                }
            }
        }

        // Cell borders and margins override edge by edge: a cell that sets its top border keeps the style's left one.
        private static readonly HashSet<string> PerEdgeProperties = new(StringComparer.Ordinal) { "tcBorders", "tcMar" };

        // Indentation and spacing inherit attribute by attribute: a numbering level that sets the left indent keeps the
        // style's right indent.
        private static readonly HashSet<string> PerAttributeProperties = new(StringComparer.Ordinal) { "ind", "spacing" };

        private static OfficeXmlNode MergeAttributes(OfficeXmlNode inherited, OfficeXmlNode overrides) {
            List<OfficeXmlAttribute> attributes = overrides.Attributes().ToList();
            if (attributes.Any(attribute => attribute.NamespaceUri != overrides.NamespaceUri)) return overrides;
            OfficeXmlNode merged = inherited.Clone();
            foreach (OfficeXmlAttribute attribute in attributes) {
                // A first-line indent and a hanging indent are one setting: setting either replaces the other.
                string? partner = attribute.LocalName switch {
                    "firstLine" => "hanging",
                    "hanging" => "firstLine",
                    "firstLineChars" => "hangingChars",
                    "hangingChars" => "firstLineChars",
                    _ => null
                };
                if (partner != null) merged.RemoveAttribute(W, partner);
                merged.SetAttribute(W, attribute.LocalName, attribute.Value);
            }
            return merged;
        }

        private static OfficeXmlNode MergeEdges(OfficeXmlNode inherited, OfficeXmlNode overrides) {
            OfficeXmlNode merged = inherited.Clone();
            foreach (OfficeXmlNode edge in overrides.Children().ToList()) {
                foreach (OfficeXmlNode existing in merged.Children().ToList()) {
                    if (EdgeName(existing) == EdgeName(edge) && existing.NamespaceUri == edge.NamespaceUri) existing.Remove();
                }
                merged.Append(ReferenceEquals(merged.Tree, edge.Tree) ? edge.Clone() : new OfficeXmlNode(merged.Tree!, merged.Tree!.ImportElement(edge.Tree!, edge.Node)));
            }
            return merged;
        }

        // Word reads left and right on a cell edge as its start and end sides, so start and left name the same edge.
        private static string EdgeName(OfficeXmlNode edge) => edge.LocalName switch {
            "start" => "left",
            "end" => "right",
            _ => edge.LocalName
        };

        private static string GetEdgeSignature(OfficeXmlNode edge) {
            string signature = GetElementSignature(edge);
            string name = EdgeName(edge);
            if (name == edge.LocalName) return signature;
            string prefix = "<" + edge.NamespaceUri + " " + edge.LocalName;
            return "<" + edge.NamespaceUri + " " + name + signature.Substring(prefix.Length);
        }

        private static bool IncludeEffectiveParagraphProperty(OfficeXmlNode element) {
            return !element.Is(W, "pStyle") && !element.Is(W, "pPrChange");
        }

        private static bool IncludeEffectiveRunProperty(OfficeXmlNode element) {
            return !element.Is(W, "rPrChange");
        }

        private static bool IncludeEffectiveRunProperty(OfficeXmlNode element, WordComparisonOptions options) {
            if (element.Is(W, "rStyle") && !options.CompareRunStyleIds) {
                return false;
            }

            return IncludeEffectiveRunProperty(element);
        }

        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<WordPartView, FormattingContextHolder> FormattingContexts = new();
        private static readonly EffectiveFormattingContext EmptyFormattingContext = new(null);

        private sealed class FormattingContextHolder {
            internal EffectiveFormattingContext? Current;
        }

        private static EffectiveFormattingContext GetEffectiveFormattingContext(WordPartView? mainPart) {
            if (mainPart == null) return EmptyFormattingContext;
            FormattingContextHolder holder = FormattingContexts.GetValue(mainPart, static _ => new FormattingContextHolder());
            EffectiveFormattingContext? current = Volatile.Read(ref holder.Current);
            if (current != null && current.IsCurrent(mainPart)) return current;
            current = new EffectiveFormattingContext(mainPart);
            Volatile.Write(ref holder.Current, current);
            return current;
        }

        /// <summary>
        /// The parts of a document that effective formatting resolves against: styles, theme, settings and numbering,
        /// read again when one of them is replaced or edited.
        /// </summary>
        private sealed class EffectiveFormattingContext {
            private static readonly string[] ThemeFontSlots = { "ascii", "hAnsi", "eastAsia", "cs" };
            private readonly OfficeXmlNode _colorScheme;
            private readonly OfficeXmlNode _fontScheme;
            private readonly OfficeXmlNode _colorMapping;
            private readonly OfficeXmlNode _fontLanguages;
            private readonly OfficeXmlNode _numbering;
            private readonly Dictionary<int, OfficeXmlNode> _abstractNumbering;
            private readonly ParagraphNumberingStyleCatalog? _numberingStyles;
            private readonly WordDocument? _document;
            private WordListNumberingResolver.StyleCatalog? _listStyles;

            internal EffectiveFormattingContext(WordPartView? mainPart) {
                StylesRoot = mainPart?.FirstPart(WordPackageView.StylesRelationshipType)?.RootNamed(W, "styles") ?? default;
                OfficeXmlNode themeElements = (mainPart?.FirstPart(WordPackageView.ThemeRelationshipType)?.Root ?? default).Child(WordXml.A, "themeElements");
                _colorScheme = themeElements.Child(WordXml.A, "clrScheme");
                _fontScheme = themeElements.Child(WordXml.A, "fontScheme");
                OfficeXmlNode settings = mainPart?.FirstPart(WordPackageView.SettingsRelationshipType)?.RootNamed(W, "settings") ?? default;
                _colorMapping = settings.Child(W, "clrSchemeMapping");
                _fontLanguages = settings.Child(W, "themeFontLang");
                _numbering = mainPart?.FirstPart(WordPackageView.NumberingRelationshipType)?.RootNamed(W, "numbering") ?? default;
                _abstractNumbering = _numbering.IsNone ? new Dictionary<int, OfficeXmlNode>() : WordListNumberingResolver.GetCanonicalAbstractDefinitions(_numbering);
                _numberingStyles = mainPart == null ? null : ParagraphNumberingStyleCatalog.Create(mainPart, comparisonWorkBudget: null);
                _document = mainPart?.Package.Document;
                // Reading can parse a part, which changes how it is held, so the states are recorded after reading.
                _sources = mainPart == null ? Array.Empty<PartState>() : SourceRelationships.Select(type => PartState.Of(mainPart.FirstPart(type))).ToArray();
            }

            private static readonly string[] SourceRelationships = {
                WordPackageView.StylesRelationshipType, WordPackageView.ThemeRelationshipType,
                WordPackageView.SettingsRelationshipType, WordPackageView.NumberingRelationshipType
            };

            private readonly PartState[] _sources;

            /// <summary>Whether the parts this context was read from are still the main part's, unchanged.</summary>
            internal bool IsCurrent(WordPartView mainPart) {
                for (int index = 0; index < SourceRelationships.Length; index++) {
                    if (!_sources[index].Matches(mainPart.FirstPart(SourceRelationships[index]))) return false;
                }
                return true;
            }

            private readonly struct PartState {
                private PartState(string? name, object? state, int version) {
                    Name = name;
                    State = state;
                    Version = version;
                }

                private string? Name { get; }
                private object? State { get; }
                private int Version { get; }

                internal static PartState Of(WordPartView? part) {
                    if (part == null) return default;
                    object? state = part.ContentState(out int version);
                    return new PartState(part.PartName, state, version);
                }

                internal bool Matches(WordPartView? part) {
                    if (part == null) return Name == null;
                    object? state = part.ContentState(out int version);
                    return string.Equals(Name, part.PartName, StringComparison.Ordinal) && ReferenceEquals(State, state) && Version == version;
                }
            }

            internal OfficeXmlNode StylesRoot { get; }

            /// <summary>
            /// The numbering level a paragraph uses: its own numbering or its style's, resolved as lists resolve them.
            /// </summary>
            internal OfficeXmlNode NumberingLevel(OfficeXmlNode paragraph) {
                if (_numbering.IsNone || _document == null ||
                    !WordListNumberingResolver.TryResolve(paragraph, _document, out WordListNumberingResolver.ResolvedNumbering numbering, _listStyles ??= WordListNumberingResolver.CreateStyleCatalog(_document))) {
                    return default;
                }

                OfficeXmlNode instance = Instance(numbering.NumberId);
                return WordListNumberingResolver.GetEffectiveLevel(instance, AbstractDefinition(instance), numbering.Level);
            }

            private OfficeXmlNode Instance(int numberId) {
                foreach (OfficeXmlNode instance in _numbering.Children(W, "num")) {
                    if (instance.WInt32("numId") == numberId) return instance;
                }
                return default;
            }

            // A definition that links to a numbering style uses the definition that style's numbering names.
            private OfficeXmlNode AbstractDefinition(OfficeXmlNode instance) {
                OfficeXmlNode definition = instance.Child(W, "abstractNumId").WInt32("val") is int id && _abstractNumbering.TryGetValue(id, out OfficeXmlNode found) ? found : default;
                string? link = ChildVal(definition, "numStyleLink");
                if (link == null || _numberingStyles == null) return definition;
                // The style may take its numbering from the style it's based on.
                OfficeXmlNode linked = _numberingStyles.ResolveNumbering(link);
                if (linked.Child(W, "numId").WInt32("val") is not int linkedNumber) return definition;
                OfficeXmlNode linkedInstance = Instance(linkedNumber);
                return linkedInstance.Child(W, "abstractNumId").WInt32("val") is int linkedId && _abstractNumbering.TryGetValue(linkedId, out OfficeXmlNode target) ? target : definition;
            }

            /// <summary>
            /// The properties with theme fonts and theme colours replaced by the fonts and colours the theme gives them,
            /// so a theme reference and the same literal value compare equal and a theme change is a formatting change.
            /// </summary>
            internal List<OfficeXmlNode> ResolveThemeReferences(List<OfficeXmlNode> properties) {
                if (_fontScheme.IsNone && _colorScheme.IsNone) return properties;
                for (int index = 0; index < properties.Count; index++) {
                    if (UsesTheme(properties[index])) properties[index] = Resolve(properties[index].Clone());
                }
                return properties;
            }

            private static bool UsesTheme(OfficeXmlNode element) {
                foreach (OfficeXmlNode node in element.DescendantElements(excludeUnknownContent: false).Prepend(element)) {
                    foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                        if (attribute.LocalName.StartsWith("theme", StringComparison.Ordinal) ||
                            attribute.LocalName is "asciiTheme" or "hAnsiTheme" or "eastAsiaTheme" or "cstheme") return true;
                    }
                }
                return false;
            }

            private OfficeXmlNode Resolve(OfficeXmlNode element) {
                foreach (OfficeXmlNode node in element.DescendantElements(excludeUnknownContent: false).Prepend(element).ToArray()) {
                    if (node.Is(W, "rFonts")) {
                        ResolveFonts(node);
                        continue;
                    }
                    // w:color keeps its colour in w:val; shading, underline and borders in w:color, and shading fills in w:fill.
                    ResolveColor(node, "themeColor", "themeTint", "themeShade", node.Is(W, "color") ? "val" : "color");
                    ResolveColor(node, "themeFill", "themeFillTint", "themeFillShade", "fill");
                }
                return element;
            }

            private void ResolveFonts(OfficeXmlNode fonts) {
                foreach (string slot in ThemeFontSlots) {
                    string selector = slot == "cs" ? "cstheme" : slot + "Theme";
                    string? reference = fonts.Attribute(W, selector);
                    string? typeface = reference == null ? null : ThemeTypeface(reference);
                    if (typeface == null) continue;
                    fonts.RemoveAttribute(W, selector);
                    fonts.SetAttribute(W, slot, typeface);
                }
            }

            /// <summary>
            /// The typeface a theme font reference names: the major or minor Latin, East Asian or complex-script font, or
            /// for East Asian and complex scripts without one, the theme's font for the script of the document's
            /// <c>w:themeFontLang</c>.
            /// </summary>
            private string? ThemeTypeface(string reference) {
                OfficeXmlNode collection = reference.StartsWith("major", StringComparison.Ordinal) ? _fontScheme.Child(WordXml.A, "majorFont")
                    : reference.StartsWith("minor", StringComparison.Ordinal) ? _fontScheme.Child(WordXml.A, "minorFont")
                    : default;
                if (collection.IsNone) return null;
                string kind = reference.Substring(5);
                string element = kind switch { "EastAsia" => "ea", "Bidi" => "cs", _ => "latin" };
                string? typeface = collection.Child(WordXml.A, element).Attribute("typeface");
                if (!string.IsNullOrEmpty(typeface)) return typeface;
                if (element == "latin") return null;

                string? script = ScriptOf(_fontLanguages.Attribute(W, element == "ea" ? "eastAsia" : "bidi"));
                if (script == null) return null;
                foreach (OfficeXmlNode font in collection.Children(WordXml.A, "font")) {
                    if (string.Equals(font.Attribute("script"), script, StringComparison.Ordinal)) return font.Attribute("typeface");
                }
                return null;
            }

            // The theme font scripts (ISO 15924) for the languages Word uses as East Asian and complex-script theme languages.
            private static string? ScriptOf(string? language) {
                if (string.IsNullOrEmpty(language)) return null;
                string lower = language!.ToLowerInvariant();
                if (lower is "zh-tw" or "zh-hk" or "zh-mo") return "Hant";
                return lower.Split('-')[0] switch {
                    "ja" => "Jpan",
                    "ko" => "Hang",
                    "zh" => "Hans",
                    "ar" or "fa" or "ur" => "Arab",
                    "he" or "yi" => "Hebr",
                    "th" => "Thai",
                    "hi" or "mr" or "sa" => "Deva",
                    _ => null
                };
            }

            private void ResolveColor(OfficeXmlNode node, string themeName, string tintName, string shadeName, string valueName) {
                string? token = node.Attribute(W, themeName);
                if (token == null) return;
                // dark1, light1, dark2 and light2 name a scheme slot directly; the others (text, background, accent and
                // hyperlink colours) go through the document's colour mapping.
                string scheme = token is "dark1" or "light1" or "dark2" or "light2"
                    ? token
                    : OfficeOpenXmlThemeColorResolver.MapSchemeColor(token, _colorMapping);
                OfficeColor? color = OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(_colorScheme, scheme);
                if (!color.HasValue) return;
                string value = WordRunFormatting.ApplyWordThemeTransforms(color.Value, node.Attribute(W, tintName), node.Attribute(W, shadeName)).ToRgbHex();
                node.RemoveAttribute(W, themeName);
                node.RemoveAttribute(W, tintName);
                node.RemoveAttribute(W, shadeName);
                node.SetAttribute(W, valueName, value);
            }
        }

        private static readonly WordPartCache<ComparisonStyles> StylesByPart =
            new(stylesPart => new ComparisonStyles(stylesPart.RootNamed(W, "styles")));

        /// <summary>The styles of the package's styles part, read again only when that part changes.</summary>
        private static ComparisonStyles GetComparisonStyles(WordPartView? mainPart) => GetComparisonStyles(mainPart, WordPackageView.StylesRelationshipType);

        private static ComparisonStyles GetComparisonStyles(WordPartView? mainPart, string relationshipType) {
            WordPartView? part = mainPart?.FirstPart(relationshipType);
            return part == null ? ComparisonStyles.Empty : StylesByPart.Get(part);
        }
    }
}
