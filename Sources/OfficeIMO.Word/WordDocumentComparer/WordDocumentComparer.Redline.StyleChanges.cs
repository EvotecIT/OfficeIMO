using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Word's compare keeps the original's document defaults and tracks what the edited document changed in the styles
    // themselves. A style the edited document defines differently, or adds, gets the settings that keep its look over the
    // original's defaults, and a changed one records its previous settings, so rejecting gives the original style back.
    public static partial class WordDocumentComparer {
        private const string StyleLigaturesNamespace = "http://schemas.microsoft.com/office/word/2010/wordml";

        // What Word uses for a setting nothing defines. A style over defaults that define it must say so itself.
        private static readonly Dictionary<string, string> UnsetStyleValues = CreateUnsetStyleValues();

        private static Dictionary<string, string> CreateUnsetStyleValues() {
            var values = new Dictionary<string, string>(StringComparer.Ordinal) {
                ["pPr/spacing/before"] = "0", ["pPr/spacing/after"] = "0", ["pPr/spacing/line"] = "240", ["pPr/spacing/lineRule"] = "auto",
                ["pPr/spacing/beforeAutospacing"] = "0", ["pPr/spacing/afterAutospacing"] = "0", ["pPr/spacing/beforeLines"] = "0", ["pPr/spacing/afterLines"] = "0",
                ["pPr/ind/left"] = "0", ["pPr/ind/right"] = "0", ["pPr/ind/firstLine"] = "0",
                ["pPr/ind/leftChars"] = "0", ["pPr/ind/rightChars"] = "0", ["pPr/ind/firstLineChars"] = "0",
                ["pPr/jc"] = "left", ["pPr/outlineLvl"] = "9", ["pPr/textAlignment"] = "auto", ["pPr/textDirection"] = "lrTb",
                ["rPr/rFonts/ascii"] = "Times New Roman", ["rPr/rFonts/hAnsi"] = "Times New Roman",
                ["rPr/rFonts/eastAsia"] = "Times New Roman", ["rPr/rFonts/cs"] = "Times New Roman",
                ["rPr/sz"] = "20", ["rPr/szCs"] = "20", ["rPr/kern"] = "0", ["rPr/spacing"] = "0", ["rPr/position"] = "0", ["rPr/w"] = "100",
                ["rPr/color"] = "auto", ["rPr/u"] = "none", ["rPr/highlight"] = "none", ["rPr/effect"] = "none", ["rPr/em"] = "none",
                ["rPr/vertAlign"] = "baseline", ["rPr/ligatures"] = "none"
            };
            foreach (string name in new[] {
                         "keepNext", "keepLines", "pageBreakBefore", "suppressLineNumbers", "suppressAutoHyphens", "bidi", "contextualSpacing",
                         "mirrorIndents", "suppressOverlap", "topLinePunct"
                     }) values["pPr/" + name] = "0";
            foreach (string name in new[] {
                         "widowControl", "kinsoku", "wordWrap", "overflowPunct", "autoSpaceDE", "autoSpaceDN", "adjustRightInd", "snapToGrid"
                     }) values["pPr/" + name] = "1";
            foreach (string name in new[] {
                         "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof",
                         "vanish", "webHidden", "rtl", "cs", "specVanish"
                     }) values["rPr/" + name] = "0";
            values["rPr/snapToGrid"] = "1";
            return values;
        }

        /// <summary>One setting of a style: its value, compared as text, and the element it is written from when it isn't a plain value.</summary>
        private readonly struct StyleSetting {
            internal StyleSetting(string value, OfficeXmlNode element = default) {
                Value = value;
                Element = element;
            }

            internal string Value { get; }
            internal OfficeXmlNode Element { get; }
        }

        /// <summary>The paragraph and run settings in effect for a style, by container, element and, where Word inherits them one by one, attribute.</summary>
        private sealed class StyleLook {
            private readonly Dictionary<string, StyleSetting> _settings;

            internal StyleLook() => _settings = new Dictionary<string, StyleSetting>(StringComparer.Ordinal);

            private StyleLook(StyleLook other) => _settings = new Dictionary<string, StyleSetting>(other._settings, StringComparer.Ordinal);

            internal IEnumerable<KeyValuePair<string, StyleSetting>> Settings => _settings;

            internal bool TryGet(string key, out StyleSetting setting) => _settings.TryGetValue(key, out setting);

            internal void Set(string key, string value) => _settings[key] = new StyleSetting(value);

            /// <summary>Whether both looks have the same settings of one container.</summary>
            internal bool Matches(StyleLook other, string container) => Covers(other, container) && other.Covers(this, container);

            private bool Covers(StyleLook other, string container) => other._settings.All(item =>
                !item.Key.StartsWith(container + "/", StringComparison.Ordinal) || _settings.TryGetValue(item.Key, out StyleSetting setting) && setting.Value == item.Value.Value);

            /// <summary>This look with the paragraph and run properties directly under <paramref name="owner"/> applied over it.</summary>
            internal StyleLook With(OfficeXmlNode owner) => With(owner.Child(W, "pPr"), owner.Child(W, "rPr"));

            internal StyleLook With(OfficeXmlNode paragraphProperties, OfficeXmlNode runProperties) {
                var look = new StyleLook(this);
                foreach (OfficeXmlNode properties in new[] { paragraphProperties, runProperties }) {
                    if (properties.IsNone) continue;
                    foreach (OfficeXmlNode child in properties.Children()) look.Apply(properties.LocalName + "/", child);
                }
                return look;
            }

            private void Apply(string container, OfficeXmlNode child) {
                // Language only matters for proofing, and a list belongs to the numbering of the document that defines it.
                if (child.LocalName is "rPrChange" or "pPrChange" or "rPr" or "sectPr" or "lang" or "numPr") return;
                string key = container + child.LocalName;
                if (child.NamespaceId != W) {
                    if (child.NamespaceUri == StyleLigaturesNamespace && child.LocalName == "ligatures") {
                        _settings[key] = new StyleSetting(child.Attributes().FirstOrDefault(attribute => attribute.LocalName == "val").Value ?? "none");
                    }
                    return;
                }
                if (key is "pPr/spacing" or "pPr/ind" or "rPr/rFonts") {
                    foreach (OfficeXmlAttribute attribute in child.Attributes()) {
                        if (attribute.NamespaceUri != child.NamespaceUri || attribute.LocalName == "hint") continue;
                        // Either side of a font slot, a theme font or a named one, replaces the other, and the theme font wins
                        // where one element has both.
                        string name = attribute.LocalName;
                        if (name.EndsWith("Theme", StringComparison.Ordinal) || name == "cstheme") {
                            _settings[key + "/" + name.Substring(0, name.Length - "Theme".Length)] = new StyleSetting("theme:" + attribute.Value);
                            continue;
                        }
                        if (key == "rPr/rFonts" && child.Attribute(W, name == "cs" ? "cstheme" : name + "Theme") != null) continue;
                        name = name switch { "start" => "left", "end" => "right", "startChars" => "leftChars", "endChars" => "rightChars", _ => name };
                        // A hanging indent is a negative first-line indent.
                        if (name is "hanging" or "hangingChars") _settings[key + "/" + (name == "hanging" ? "firstLine" : "firstLineChars")] = new StyleSetting(attribute.Value == "0" ? "0" : "-" + attribute.Value);
                        else _settings[key + "/" + name] = new StyleSetting(attribute.Value);
                    }
                    return;
                }
                if (key is "pPr/tabs" or "pPr/pBdr") {
                    foreach (OfficeXmlNode item in child.Elements()) {
                        if (item.NamespaceId != W) continue;
                        string itemKey = key + "/" + (item.LocalName == "tab" ? item.Attribute(W, "pos") : item.LocalName);
                        if (item.LocalName == "tab" ? item.Attribute(W, "val") == "clear" : item.Attribute(W, "val") is null or "nil" or "none") _settings.Remove(itemKey);
                        else _settings[itemKey] = new StyleSetting(Signature(item), item);
                    }
                    return;
                }
                if (UnsetStyleValues.TryGetValue(key, out string? unset)) {
                    // Without a value an on/off setting is on; any other is kept as it is written.
                    string? stored = child.Attribute(W, "val");
                    if (stored == null && (unset is not ("0" or "1") || key is "rPr/kern" or "rPr/spacing" or "rPr/position")) {
                        _settings[key] = new StyleSetting(Signature(child), child);
                        return;
                    }
                    string value = stored ?? "1";
                    if (unset is "0" or "1") value = value switch { "true" or "on" => "1", "false" or "off" => "0", _ => value };
                    if (key == "pPr/jc" && value == "start") value = "left";
                    // A theme color or an underline color comes with the value.
                    OfficeXmlNode element = child.Attributes().Count(attribute => attribute.NamespaceUri == child.NamespaceUri) > 1 ? child : default;
                    _settings[key] = element.Exists ? new StyleSetting(Signature(child), child) : new StyleSetting(value);
                    return;
                }
                _settings[key] = new StyleSetting(Signature(child), child);
            }

            private static string Signature(OfficeXmlNode element) => GetElementSignature(element);
        }

        /// <summary>
        /// The settings a document's defaults give every style. Word reads a document without them, or without either half,
        /// with those of its own new documents; a half that is there but empty sets nothing.
        /// </summary>
        private static StyleLook DefaultStyleLook(OfficeXmlNode styles) {
            OfficeXmlNode defaults = styles.Child(W, "docDefaults");
            OfficeXmlNode paragraph = defaults.Child(W, "pPrDefault");
            OfficeXmlNode run = defaults.Child(W, "rPrDefault");
            StyleLook look = new StyleLook().With(paragraph.Child(W, "pPr"), run.Child(W, "rPr"));
            if (paragraph.IsNone) {
                look.Set("pPr/spacing/after", "160");
                look.Set("pPr/spacing/line", "278");
                look.Set("pPr/spacing/lineRule", "auto");
            }
            if (run.IsNone) {
                foreach ((string slot, string theme) in new[] { ("ascii", "minorHAnsi"), ("hAnsi", "minorHAnsi"), ("eastAsia", "minorEastAsia"), ("cs", "minorBidi") }) {
                    look.Set("rPr/rFonts/" + slot, "theme:" + theme);
                }
                look.Set("rPr/sz", "24");
                look.Set("rPr/szCs", "24");
                look.Set("rPr/kern", "2");
                look.Set("rPr/ligatures", "standardContextual");
            }
            return look;
        }

        /// <summary>
        /// Gives the redline's styles the original's document defaults: every style of the edited document keeps its look
        /// through settings of its own, and one the original defines differently records the original's settings as a
        /// tracked formatting change. A style both documents define alike stays as it is and shows the original's defaults.
        /// </summary>
        private static void TrackStyleChanges(WordPackageView target, OfficeXmlNode sourceStyles, OfficeXmlNode targetStyles, HashSet<string> editedStyleIds,
            bool sameDefaultParagraphStyle, WordComparisonOptions options) {
            var original = new StyleSheetLooks(sourceStyles);
            // Text of an edited document without a default paragraph style shows its document defaults. The redline's default
            // style, the one carried over for deleted text or a new one, has to show them instead.
            OfficeXmlNode added = default;
            if (!targetStyles.Children(W, "style").ToList().Any(style => IsDefaultParagraphStyle(style) && editedStyleIds.Contains(style.Attribute(W, "styleId") ?? string.Empty))) {
                MarkDefaultParagraphStyle(targetStyles);
                added = DefaultParagraphStyle(targetStyles);
                if (added.IsNone) added = AddDefaultParagraphStyle(sourceStyles, targetStyles);
            }
            var edited = new StyleSheetLooks(targetStyles);
            // Read before anything changes.
            List<OfficeXmlNode> styles = edited.Styles.ToList();
            Dictionary<OfficeXmlNode, StyleLook> wanted = styles.ToDictionary(style => style, style => style == added && !sameDefaultParagraphStyle ? edited.Defaults : edited.Look(style));
            var accepted = new Dictionary<OfficeXmlNode, StyleLook>();
            var rejected = new Dictionary<OfficeXmlNode, StyleLook>();
            StyleLook originalDefaults = original.Defaults;
            // A style changes how text looks, not the settings on the text.
            bool track = options.TrackFormattingFindings && options.CompareEffectiveFormatting;
            bool trackParagraphs = track && RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph);
            bool trackRuns = track && options.CompareRunFormatting && RedlineStories.IncludesScope(options, WordComparisonScope.Run);

            foreach (OfficeXmlNode style in styles) Resolve(style, 0);

            void Resolve(OfficeXmlNode style, int depth) {
                if (accepted.ContainsKey(style)) return;
                bool paragraph = StyleType(style) == "paragraph";
                StyleLook acceptedBase = paragraph ? originalDefaults : new StyleLook();
                StyleLook rejectedBase = acceptedBase;
                OfficeXmlNode parent = edited.Parent(style);
                if (parent.Exists && depth < StyleSheetLooks.MaximumDepth) {
                    Resolve(parent, depth + 1);
                    acceptedBase = accepted[parent];
                    rejectedBase = rejected[parent];
                }

                string? key = StyleNameKey(style);
                OfficeXmlNode match = key == null ? default : original.Named(key);
                if (match.IsNone && IsDefaultParagraphStyle(style)) match = DefaultParagraphStyle(sourceStyles);
                // Text of an original without a default paragraph style shows its document defaults.
                bool unnamed = match.IsNone && IsDefaultParagraphStyle(style);
                bool isEdited = style == added || editedStyleIds.Contains(style.Attribute(W, "styleId") ?? string.Empty);
                // A style carried over for deleted text is the original's, and one both define alike has no change to track.
                if (!isEdited || (match.Exists || unnamed) && (IsDefaultParagraphStyle(style) ? sameDefaultParagraphStyle : HaveSameStyleSettings(original, match, edited, style))) {
                    accepted[style] = acceptedBase.With(style);
                    rejected[style] = !isEdited || unnamed ? rejectedBase.With(style) : original.Look(match);
                    return;
                }

                foreach (string change in new[] { "pPrChange", "rPrChange" }) style.Child(W, change.Substring(0, 3)).RemoveChildren(W, change);
                Dictionary<string, OfficeXmlNode> previous = new(StringComparer.Ordinal);
                if (match.Exists || unnamed) {
                    StyleLook originalLook = unnamed ? original.Defaults : original.Look(match);
                    foreach (string name in StylePropertyNames) {
                        if (name == "pPr" && !paragraph) continue;
                        OfficeXmlNode properties = match.Child(W, name).Exists ? ImportWordDiffElement(style, match.Child(W, name)) : style.CreateElement(W, name);
                        properties.RemoveChildren(W, name + "Change");
                        if (name == "pPr") CarryNumberingReference(NumberingCarriedInto(target), properties);
                        previous[name] = properties;
                    }
                    KeepLook(name => previous[name], rejectedBase, originalLook, paragraph);
                    rejected[style] = originalLook;
                }

                KeepLook(name => EnsureStyleProperties(style, name), acceptedBase, wanted[style], paragraph);
                accepted[style] = wanted[style];
                if (previous.Count == 0) {
                    rejected[style] = rejectedBase.With(style);
                    return;
                }
                // Word takes a missing record for a style without settings, so a change of either half records both.
                if (!previous.Any(entry => (entry.Key == "pPr" ? trackParagraphs : trackRuns) &&
                    !(HaveSameSettings(style.Child(W, entry.Key), entry.Value) && rejected[style].Matches(accepted[style], entry.Key)))) return;
                foreach (KeyValuePair<string, OfficeXmlNode> entry in previous) {
                    OfficeXmlNode properties = EnsureStyleProperties(style, entry.Key);
                    // Word reads the settings before a change on their own, without the defaults and the base style behind
                    // them, so they are written out in full.
                    // The half that isn't tracked is recorded as it is now.
                    bool tracked = entry.Key == "pPr" ? trackParagraphs : trackRuns;
                    OfficeXmlNode before = tracked ? entry.Value : properties.Clone();
                    WriteFullLook(before, (tracked ? rejected : accepted)[style], entry.Key);
                    OfficeXmlNode change = properties.CreateElement(W, entry.Key + "Change");
                    SetRevisionAttributes(change, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
                    change.Append(before);
                    properties.Append(change);
                }
            }
        }

        private static bool IsDefaultParagraphStyle(OfficeXmlNode style) =>
            StyleType(style) == "paragraph" && style.Attribute(W, "default") is "1" or "true" or "on";

        /// <summary>Adds a default paragraph style without settings; none when its id is taken by another style.</summary>
        private static OfficeXmlNode AddDefaultParagraphStyle(OfficeXmlNode sourceStyles, OfficeXmlNode targetStyles) {
            OfficeXmlNode match = DefaultParagraphStyle(sourceStyles);
            string id = match.Attribute(W, "styleId") ?? "Normal", name = match.Child(W, "name").Attribute(W, "val") ?? "Normal";
            if (StyleIds(targetStyles).Contains(id)) return default;
            OfficeXmlNode style = targetStyles.CreateElement(W, "style");
            style.SetAttribute(W, "type", "paragraph");
            style.SetAttribute(W, "default", "1");
            style.SetAttribute(W, "styleId", id);
            style.Append(style.CreateElement(W, "name")).SetAttribute(W, "val", name);
            targetStyles.Append(style);
            return style;
        }

        private static readonly string[] StylePropertyNames = { "pPr", "rPr" };

        private static string StyleType(OfficeXmlNode style) => style.Attribute(W, "type") ?? "paragraph";

        private static OfficeXmlNode EnsureStyleProperties(OfficeXmlNode style, string name) => style.GetOrAddChild(W, name, WStyleView.Order);

        private static bool HaveSameSettings(OfficeXmlNode first, OfficeXmlNode second) {
            static string Signature(OfficeXmlNode properties) => properties.IsNone ? string.Empty
                : string.Concat(properties.Elements().Select(child => GetElementSignature(child)).OrderBy(value => value, StringComparer.Ordinal));
            return string.Equals(Signature(first), Signature(second), StringComparison.Ordinal);
        }

        // Whether two styles of one name set the same formatting themselves over a base of one name.
        private static bool HaveSameStyleSettings(StyleSheetLooks original, OfficeXmlNode originalStyle, StyleSheetLooks edited, OfficeXmlNode editedStyle) {
            OfficeXmlNode originalParent = original.Parent(originalStyle), editedParent = edited.Parent(editedStyle);
            return string.Equals(originalParent.Exists ? StyleNameKey(originalParent) : null, editedParent.Exists ? StyleNameKey(editedParent) : null, StringComparison.Ordinal) &&
                HaveSameSettings(originalStyle.Child(W, "pPr"), editedStyle.Child(W, "pPr")) && HaveSameSettings(originalStyle.Child(W, "rPr"), editedStyle.Child(W, "rPr")) &&
                !NamesAnotherList(originalStyle.Child(W, "pPr"), editedStyle.Child(W, "pPr"));
        }

        /// <summary>Adds to a style's properties what they need over <paramref name="inherited"/> to give <paramref name="wanted"/>.</summary>
        private static void KeepLook(Func<string, OfficeXmlNode> properties, StyleLook inherited, StyleLook wanted, bool paragraph) {
            StyleLook current = inherited;
            foreach (string container in StylePropertyNames) {
                if (container == "pPr" && !paragraph) continue;
                OfficeXmlNode own = properties(container);
                current = container == "pPr" ? current.With(own, default) : current.With(default, own);
                foreach (KeyValuePair<string, StyleSetting> setting in wanted.Settings.Where(item => item.Key.StartsWith(container, StringComparison.Ordinal)).ToList()) {
                    if (EffectiveValue(current, setting.Key) != setting.Value.Value) WriteStyleSetting(own, setting.Key, setting.Value);
                }
                foreach (KeyValuePair<string, StyleSetting> setting in current.Settings.Where(item => item.Key.StartsWith(container, StringComparison.Ordinal)).ToList()) {
                    if (wanted.TryGet(setting.Key, out _)) continue;
                    if (UnsetStyleValues.TryGetValue(setting.Key, out string? unset)) {
                        if (setting.Value.Value != unset) WriteStyleSetting(own, setting.Key, new StyleSetting(unset));
                    } else if (setting.Key.StartsWith("pPr/tabs/", StringComparison.Ordinal) || setting.Key.StartsWith("pPr/pBdr/", StringComparison.Ordinal)) {
                        WriteStyleSetting(own, setting.Key, new StyleSetting("clear"));
                    } else if (setting.Key is "pPr/shd" or "rPr/shd") {
                        WriteStyleSetting(own, setting.Key, new StyleSetting("clear"));
                    } else if (setting.Key == "rPr/bdr") {
                        WriteStyleSetting(own, setting.Key, new StyleSetting("nil"));
                    }
                }
                if (own.Parent.Exists && own.FirstChild.IsNone) own.Remove();
            }

            static string? EffectiveValue(StyleLook look, string key) =>
                look.TryGet(key, out StyleSetting setting) ? setting.Value : UnsetStyleValues.TryGetValue(key, out string? unset) ? unset : null;
        }

        private static void WriteFullLook(OfficeXmlNode properties, StyleLook look, string container) {
            StyleLook own = container == "pPr" ? new StyleLook().With(properties, default) : new StyleLook().With(default, properties);
            foreach (KeyValuePair<string, StyleSetting> setting in look.Settings) {
                if (setting.Key.StartsWith(container + "/", StringComparison.Ordinal) && !own.TryGet(setting.Key, out _)) WriteStyleSetting(properties, setting.Key, setting.Value);
            }
        }

        private static void WriteStyleSetting(OfficeXmlNode properties, string key, StyleSetting setting) {
            string[] path = key.Split('/');
            OfficeXmlChildOrder order = path[0] == "pPr" ? ParagraphDefaultsOrder : RunDefaultsOrder;
            string name = path[1];
            if (name == "ligatures") {
                foreach (OfficeXmlNode existing in properties.Children().ToList().Where(child => child.NamespaceUri == StyleLigaturesNamespace && child.LocalName == name)) existing.Remove();
                OfficeXmlNode ligatures = properties.CreateElement(StyleLigaturesNamespace, name, "w14");
                properties.Append(ligatures);
                WordXmlNodes.SetAttribute(ligatures, "w14", StyleLigaturesNamespace, "val", setting.Value);
                return;
            }
            if (path.Length == 2) {
                OfficeXmlNode element = setting.Element.Exists ? ImportWordDiffElement(properties, setting.Element) : properties.CreateElement(W, name);
                if (setting.Element.IsNone) element.SetAttribute(W, "val", setting.Value);
                if (name == "shd" && setting.Element.IsNone) {
                    element.SetAttribute(W, "color", "auto");
                    element.SetAttribute(W, "fill", "auto");
                }
                properties.RemoveChildren(W, name);
                properties.InsertOrdered(element, order);
                return;
            }

            OfficeXmlNode parent = properties.GetOrAddChild(W, name, order);
            if (name is "tabs" or "pBdr") {
                OfficeXmlNode existing = parent.Elements().FirstOrDefault(child => name == "tabs" ? child.Attribute(W, "pos") == path[2] : child.LocalName == path[2]);
                if (existing.Exists) existing.Remove();
                OfficeXmlNode item = setting.Element.Exists ? ImportWordDiffElement(parent, setting.Element) : parent.CreateElement(W, name == "tabs" ? "tab" : path[2]);
                if (setting.Element.IsNone) {
                    item.SetAttribute(W, "val", name == "tabs" ? "clear" : "nil");
                    if (name == "tabs") item.SetAttribute(W, "pos", path[2]);
                }
                parent.InsertOrdered(item, name == "tabs" ? TabOrder : ParagraphBorderOrder);
                return;
            }

            string slot = path[2];
            if (name == "rFonts") {
                string theme = slot == "cs" ? "cstheme" : slot + "Theme";
                parent.RemoveAttribute(W, slot);
                parent.RemoveAttribute(W, theme);
                if (setting.Value.StartsWith("theme:", StringComparison.Ordinal)) parent.SetAttribute(W, theme, setting.Value.Substring("theme:".Length));
                else parent.SetAttribute(W, slot, setting.Value);
                return;
            }
            if (slot is "firstLine" or "firstLineChars") {
                string hanging = slot == "firstLine" ? "hanging" : "hangingChars";
                parent.RemoveAttribute(W, slot);
                parent.RemoveAttribute(W, hanging);
                bool negative = setting.Value.StartsWith("-", StringComparison.Ordinal);
                parent.SetAttribute(W, negative ? hanging : slot, negative ? setting.Value.Substring(1) : setting.Value);
                return;
            }
            string? alias = slot switch { "left" => "start", "right" => "end", "leftChars" => "startChars", "rightChars" => "endChars", _ => null };
            if (alias != null) parent.RemoveAttribute(W, alias);
            parent.SetAttribute(W, slot, setting.Value);
            // A line height without its rule reads as a multiple of single spacing.
            if (slot == "line" && parent.Attribute(W, "lineRule") == null) parent.SetAttribute(W, "lineRule", "auto");
        }

        private static readonly OfficeXmlChildOrder TabOrder = WordXml.ChildOrder(W, "tab");
        private static readonly OfficeXmlChildOrder ParagraphBorderOrder = WordXml.ChildOrder(W, "top", "left", "bottom", "right", "between", "bar");

        /// <summary>The styles of one styles part with the look each has over the part's document defaults.</summary>
        private sealed class StyleSheetLooks {
            internal const int MaximumDepth = 64;
            private readonly Dictionary<string, OfficeXmlNode> _byId = new(StringComparer.Ordinal);
            private readonly Dictionary<string, OfficeXmlNode> _byName = new(StringComparer.Ordinal);

            internal StyleSheetLooks(OfficeXmlNode styles) {
                Defaults = DefaultStyleLook(styles);
                foreach (OfficeXmlNode style in styles.Children(W, "style").ToList()) {
                    if (StyleType(style) is not ("paragraph" or "character")) continue;
                    if (style.Attribute(W, "styleId") is { Length: > 0 } id && !_byId.ContainsKey(id)) _byId.Add(id, style);
                    else continue;
                    if (StyleNameKey(style) is { } name && !_byName.ContainsKey(name)) _byName.Add(name, style);
                }
            }

            internal StyleLook Defaults { get; }

            internal IEnumerable<OfficeXmlNode> Styles => _byId.Values;

            internal OfficeXmlNode Named(string nameKey) => _byName.TryGetValue(nameKey, out OfficeXmlNode style) ? style : default;

            internal OfficeXmlNode Parent(OfficeXmlNode style) =>
                style.Child(W, "basedOn").Attribute(W, "val") is { } id && _byId.TryGetValue(id, out OfficeXmlNode parent) && StyleType(parent) == StyleType(style) ? parent : default;

            internal StyleLook Look(OfficeXmlNode style) {
                var chain = new List<OfficeXmlNode>();
                for (OfficeXmlNode node = style; node.Exists && chain.Count < MaximumDepth && !chain.Contains(node); node = Parent(node)) chain.Add(node);
                StyleLook look = StyleType(style) == "paragraph" ? Defaults : new StyleLook();
                for (int index = chain.Count - 1; index >= 0; index--) look = look.With(chain[index]);
                return look;
            }
        }
    }
}
