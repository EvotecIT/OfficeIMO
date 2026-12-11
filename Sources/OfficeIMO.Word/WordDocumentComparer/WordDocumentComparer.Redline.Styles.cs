using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Styles of the source that the target doesn't define. Word's compare keeps a deleted paragraph's style, so its pages
    // keep their look: a heading stays a heading and a bulleted item keeps its bullet. The definitions the redline uses but
    // lacks are copied from the source, with the styles they build on.
    public static partial class WordDocumentComparer {
        private static readonly string[] StyledStoryRelationshipTypes = {
            WordPackageView.HeaderRelationshipType, WordPackageView.FooterRelationshipType, WordPackageView.FootnotesRelationshipType,
            WordPackageView.EndnotesRelationshipType, WordPackageView.CommentsRelationshipType
        };

        /// <summary>
        /// Gives the redline the original document's document defaults, compatibility settings and theme, as Word's compare
        /// does: its result keeps the original's base formatting and shows the edited document's content in it.
        /// </summary>
        /// <param name="source">The original document.</param>
        /// <param name="target">The redline, built on the edited document.</param>
        /// <param name="sameDefaultParagraphStyle">
        /// Whether the two documents had the same default paragraph style before the redline carried any source styles.
        /// When they differ, Word writes the edited one into its result with the edited document's defaults folded in, so
        /// its text keeps the edited document's look: the defaults stay as they are.
        /// </param>
        private static void KeepSourceBaseFormatting(WordPackageView source, WordPackageView target, bool sameDefaultParagraphStyle) {
            if (source.Main is not { } sourceMain || target.Main is not { } targetMain) return;

            OfficeXmlNode sourceStyles = StylesOf(sourceMain);
            OfficeXmlNode targetStyles = StylesOf(targetMain);
            OfficeXmlNode sourceDefaults = sourceStyles.Child(W, "docDefaults");
            if (sameDefaultParagraphStyle && sourceStyles.Exists && targetStyles.Exists) {
                OfficeXmlNode targetDefaults = targetStyles.Child(W, "docDefaults");
                // An original without document defaults gives the redline none either, so nothing the edited document
                // set as a default stays.
                if (sourceDefaults.Exists) {
                    targetStyles.InsertBefore(ImportWordDiffElement(targetStyles, sourceDefaults), targetDefaults.Exists ? targetDefaults : targetStyles.FirstChild);
                }
                if (targetDefaults.Exists) targetDefaults.Remove();
            } else if (!sourceStyles.Exists && targetStyles.Exists) {
                UseWordDefaultDocumentDefaults(targetStyles);
            }

            OfficeXmlNode sourceSettings = sourceMain.FirstPart(WordPackageView.SettingsRelationshipType)?.RootNamed(W, "settings") ?? default;
            OfficeXmlNode targetSettings = targetMain.FirstPart(WordPackageView.SettingsRelationshipType)?.RootNamed(W, "settings") ?? default;
            OfficeXmlNode sourceCompat = sourceSettings.Child(W, "compat");
            // An original without compatibility options keeps the edited document's: Word reads such a document in its
            // Word 2007 layout, which Word for Mac fails to render for some redlined text boxes.
            if (sourceCompat.Exists && targetSettings.Exists) {
                WordSettingsXml.SetChild(targetSettings, ImportWordDiffElement(targetSettings, sourceCompat), WordSettingsXml.SettingsOrder);
            }

            // Only between parts written alike: a theme read from a strict document keeps its own namespaces.
            WordPartView? sourceTheme = sourceMain.FirstPart(WordPackageView.ThemeRelationshipType);
            WordPartView? targetTheme = targetMain.FirstPart(WordPackageView.ThemeRelationshipType);
            if (sourceTheme != null && targetTheme != null && sourceTheme.Root.Exists && targetTheme.Root.Exists &&
                sourceTheme.Root.NamespaceUri == targetTheme.Root.NamespaceUri && sourceTheme.Root.LocalName == targetTheme.Root.LocalName) {
                targetTheme.ReplaceContent(sourceTheme.ReadBytes());
            }
        }

        /// <summary>
        /// An original without a styles part takes Word's default document settings when Word opens it, and the compare
        /// result keeps them: 12-point text, 8 points after each paragraph and 1.16 line spacing. The edited document's
        /// fonts and language stay.
        /// </summary>
        private static void UseWordDefaultDocumentDefaults(OfficeXmlNode styles) {
            OfficeXmlNode defaults = styles.Child(W, "docDefaults");
            if (!defaults.Exists) defaults = styles.InsertBefore(styles.CreateElement(W, "docDefaults"), styles.FirstChild);

            OfficeXmlNode runProperties = WordSettingsXml.EnsureChild(WordSettingsXml.EnsureChild(defaults, "rPrDefault", DocumentDefaultsOrder), "rPr", PropertiesOrder);
            foreach (string name in new[] { "sz", "szCs" }) {
                OfficeXmlNode size = runProperties.CreateElement(W, name);
                size.SetAttribute(W, "val", "24");
                WordSettingsXml.SetChild(runProperties, size, RunDefaultsOrder);
            }

            OfficeXmlNode paragraphProperties = WordSettingsXml.EnsureChild(WordSettingsXml.EnsureChild(defaults, "pPrDefault", DocumentDefaultsOrder), "pPr", PropertiesOrder);
            OfficeXmlNode spacing = paragraphProperties.CreateElement(W, "spacing");
            spacing.SetAttribute(W, "after", "160");
            spacing.SetAttribute(W, "line", "278");
            spacing.SetAttribute(W, "lineRule", "auto");
            WordSettingsXml.SetChild(paragraphProperties, spacing, ParagraphDefaultsOrder);
        }

        private static readonly OfficeXmlChildOrder DocumentDefaultsOrder = WordXml.ChildOrder(W, "rPrDefault", "pPrDefault");
        private static readonly OfficeXmlChildOrder PropertiesOrder = WordXml.ChildOrder(W, "rPr", "pPr");
        private static readonly OfficeXmlChildOrder RunDefaultsOrder = WordXml.ChildOrder(W,
            "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
            "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u",
            "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath");
        private static readonly OfficeXmlChildOrder ParagraphDefaultsOrder = WordXml.ChildOrder(W,
            "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd",
            "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi",
            "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
            "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange");

        private static OfficeXmlNode StylesOf(WordPartView main) =>
            main.FirstPart(WordPackageView.StylesRelationshipType)?.RootNamed(W, "styles") ?? default;

        private static bool HaveSameDefaultParagraphStyle(WordPackageView source, WordPackageView target) =>
            source.Main is { } sourceMain && target.Main is { } targetMain &&
            HaveSameDefaultParagraphStyle(StylesOf(sourceMain), StylesOf(targetMain));

        private static bool HaveSameDefaultParagraphStyle(OfficeXmlNode sourceStyles, OfficeXmlNode targetStyles) {
            return string.Equals(Markup(DefaultParagraphStyle(sourceStyles)), Markup(DefaultParagraphStyle(targetStyles)), StringComparison.Ordinal);

            static OfficeXmlNode DefaultParagraphStyle(OfficeXmlNode styles) => styles.Children(W, "style").ToList()
                .FirstOrDefault(style => style.Attribute(W, "type") == "paragraph" && style.Attribute(W, "default") is "1" or "true" or "on");
            // The style's settings as names, attributes and text, without the revision-save ids Word stamps on it and the
            // flags that only place it in Word's style gallery and lists: those don't change how the style formats text. Its
            // name is read without case, as Word reads the names of its built-in styles.
            static string Markup(OfficeXmlNode style) {
                var text = new System.Text.StringBuilder();
                if (style.Exists) Append(style);
                return text.ToString();

                void Append(OfficeXmlNode element) {
                    text.Append('<').Append(element.NamespaceUri).Append(':').Append(element.LocalName);
                    foreach (OfficeXmlAttribute attribute in element.Attributes()
                                 .Where(attribute => attribute.NamespaceUri != "http://www.w3.org/2000/xmlns/" && !attribute.LocalName.StartsWith("rsid", StringComparison.Ordinal))
                                 .OrderBy(attribute => attribute.NamespaceUri + ":" + attribute.LocalName, StringComparer.Ordinal)) {
                        text.Append(' ').Append(attribute.NamespaceUri).Append(':').Append(attribute.LocalName).Append('=')
                            .Append(element.NamespaceId == W && element.LocalName == "name" ? attribute.Value.ToLowerInvariant() : attribute.Value);
                    }
                    text.Append('>');
                    List<OfficeXmlNode> children = element.Children().ToList();
                    if (children.Count == 0) text.Append(element.InnerText);
                    foreach (OfficeXmlNode child in children) {
                        if (!(child.NamespaceId == W && StyleListingElements.Contains(child.LocalName))) Append(child);
                    }
                    text.Append("</>");
                }
            }
        }

        private static readonly HashSet<string> StyleListingElements = new(StringComparer.Ordinal) {
            "rsid", "qFormat", "uiPriority", "semiHidden", "unhideWhenUsed", "locked", "personal", "personalCompose", "personalReply", "autoRedefine", "hidden"
        };

        /// <summary>
        /// Copies into the redline's styles the source definitions of styles its stories use and it doesn't define, with
        /// the styles they are based on or linked to, and the lists their paragraph properties name.
        /// </summary>
        private static void CarryStyles(WordPackageView source, WordPackageView target) {
            if (source.Main is not { } sourceMain || target.Main is not { } targetMain) return;
            OfficeXmlNode sourceStyles = StylesOf(sourceMain);
            OfficeXmlNode targetStyles = StylesOf(targetMain);
            if (sourceStyles.IsNone || targetStyles.IsNone) return;

            var defined = new HashSet<string>(StyleIds(targetStyles), StringComparer.Ordinal);
            Dictionary<string, OfficeXmlNode> sourceById = sourceStyles.Children(W, "style").ToList()
                .Where(style => style.Attribute(W, "styleId") is { Length: > 0 })
                .GroupBy(style => style.Attribute(W, "styleId")!, StringComparer.Ordinal)
                .ToDictionary(group => group.Key, group => group.First(), StringComparer.Ordinal);

            // Word matches styles by name: a source style the redline lacks under its id but defines under the same name
            // (a localized id such as "Ttulo1" for "heading 1") gives its text the redline's style of that name.
            Dictionary<string, string> targetIdByName = targetStyles.Children(W, "style").ToList()
                .Where(style => style.Attribute(W, "styleId") is { Length: > 0 } && StyleNameKey(style) is not null)
                .GroupBy(style => StyleNameKey(style)!, StringComparer.Ordinal)
                .ToDictionary(group => group.Key, group => group.First().Attribute(W, "styleId")!, StringComparer.Ordinal);
            string? SameNamedTargetStyle(string id) =>
                sourceById.TryGetValue(id, out OfficeXmlNode style) && StyleNameKey(style) is { } key && targetIdByName.TryGetValue(key, out string? targetId) ? targetId : null;

            Dictionary<string, OfficeXmlNode> targetById = targetStyles.Children(W, "style").ToList()
                .Where(style => style.Attribute(W, "styleId") is { Length: > 0 })
                .GroupBy(style => style.Attribute(W, "styleId")!, StringComparer.Ordinal)
                .ToDictionary(group => group.Key, group => group.First(), StringComparer.Ordinal);
            // A paragraph numbered by its source style keeps that number when the edited document's style of the same name
            // isn't numbered: the list is carried and named on the paragraph, so rejecting the removal restores it.
            void KeepStyleNumbering(OfficeXmlNode properties, string sourceId, string targetId) {
                if (!properties.Is(W, "pPr") || properties.Child(W, "numPr").Exists) return;
                (string? numId, string? level) = StyleNumbering(sourceById, sourceId);
                if (numId is null or "0" || StyleNumbering(targetById, targetId).NumId != null || !CarryNumbering(target, numId)) return;
                OfficeXmlNode numbering = properties.CreateElement(W, "numPr");
                if (level != null) numbering.Append(properties.CreateElement(W, "ilvl")).SetAttribute(W, "val", level);
                numbering.Append(properties.CreateElement(W, "numId")).SetAttribute(W, "val", numId);
                properties.InsertOrdered(numbering, ParagraphDefaultsOrder);
            }

            var pending = new Queue<string>();
            void CarryReferences(OfficeXmlNode root) {
                foreach (OfficeXmlNode reference in root.DescendantElements(excludeUnknownContent: false)
                             .Where(element => element.NamespaceId == W && element.LocalName is "pStyle" or "rStyle" or "tblStyle").ToList()) {
                    if (reference.Attribute(W, "val") is not { Length: > 0 } id || defined.Contains(id)) continue;
                    if (SameNamedTargetStyle(id) is { } targetId) {
                        if (reference.LocalName == "pStyle") KeepStyleNumbering(reference.Parent, id, targetId);
                        reference.SetAttribute(W, "val", targetId);
                    } else {
                        pending.Enqueue(id);
                    }
                }
            }
            IEnumerable<OfficeXmlNode> roots = new[] { targetMain.Root }
                .Concat(StyledStoryRelationshipTypes.SelectMany(type => targetMain.Parts(type)).Select(part => part.Root));
            foreach (OfficeXmlNode root in roots) CarryReferences(root);
            // A list copied from the source names the styles its levels belong to: they follow the paragraphs' styles, so a
            // level found through its style still is. The redline's own lists are left alone.
            int carriedLists = 0;
            void CarryListReferences() {
                IReadOnlyList<OfficeXmlNode> lists = CarriedNumberingDefinitions(target);
                for (; carriedLists < lists.Count; carriedLists++) CarryReferences(lists[carriedLists]);
            }
            CarryListReferences();
            if (pending.Count == 0) return;

            WordDocumentMerge.MergeOwnedNamespaces(sourceStyles, targetStyles);
            while (pending.Count > 0) {
                string id = pending.Dequeue();
                if (defined.Contains(id) || !sourceById.TryGetValue(id, out OfficeXmlNode style)) continue;
                defined.Add(id);
                OfficeXmlNode copy = ImportWordDiffElement(targetStyles, style);
                OfficeXmlNode numbering = copy.Child(W, "pPr").Child(W, "numPr");
                if (numbering.Child(W, "numId").Attribute(W, "val") is { } numId && !CarryNumbering(target, numId)) numbering.Remove();
                CarryListReferences();
                targetStyles.Append(copy);
                foreach (string related in new[] { "basedOn", "link", "next" }) {
                    if (copy.Child(W, related).Attribute(W, "val") is { Length: > 0 } relatedId && !defined.Contains(relatedId)) {
                        // A following style the source lacks too is only a hint for typing: drop it rather than name nothing.
                        if (related == "next" && !sourceById.ContainsKey(relatedId)) copy.Child(W, related).Remove();
                        else if (SameNamedTargetStyle(relatedId) is { } targetId) copy.Child(W, related).SetAttribute(W, "val", targetId);
                        else pending.Enqueue(relatedId);
                    }
                }
            }
        }

        // The list and level a paragraph style gives, each from the nearest style in its basedOn chain that names it.
        private static (string? NumId, string? Level) StyleNumbering(Dictionary<string, OfficeXmlNode> styles, string id) {
            string? numId = null, level = null;
            var seen = new HashSet<string>(StringComparer.Ordinal);
            for (string? current = id; current != null && seen.Add(current) && styles.TryGetValue(current, out OfficeXmlNode style);
                 current = style.Child(W, "basedOn").Attribute(W, "val")) {
                OfficeXmlNode numbering = style.Child(W, "pPr").Child(W, "numPr");
                numId ??= numbering.Child(W, "numId").Attribute(W, "val");
                level ??= numbering.Child(W, "ilvl").Attribute(W, "val");
            }
            return (numId, level);
        }

        // A style's type and name, without case as Word reads the names of its built-in styles.
        private static string? StyleNameKey(OfficeXmlNode style) =>
            style.Child(W, "name").Attribute(W, "val") is { Length: > 0 } name ? (style.Attribute(W, "type") ?? "paragraph") + "\n" + name.ToLowerInvariant() : null;

        private static IEnumerable<string> StyleIds(OfficeXmlNode styles) =>
            styles.Children(W, "style").ToList().Select(style => style.Attribute(W, "styleId")).OfType<string>();
    }
}
