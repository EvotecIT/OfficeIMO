using System.Globalization;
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
        /// Gives the redline the original document's document defaults, compatibility and layout settings and theme, as
        /// Word's compare does. What the edited document's styles need over those defaults goes in the styles, with the
        /// original's settings as a tracked change.
        /// </summary>
        /// <param name="source">The original document.</param>
        /// <param name="target">The redline, built on the edited document.</param>
        /// <param name="editedStyleIds">The styles the edited document defines, without those carried over for deleted text.</param>
        /// <param name="options">The comparison options.</param>
        private static void KeepSourceBaseFormatting(WordPackageView source, WordPackageView target, HashSet<string> editedStyleIds, WordComparisonOptions options) {
            if (source.Main is not { } sourceMain || target.Main is not { } targetMain) return;

            OfficeXmlNode sourceStyles = StylesOf(sourceMain);
            OfficeXmlNode targetStyles = StylesOf(targetMain);
            OfficeXmlNode sourceDefaults = sourceStyles.Child(W, "docDefaults");
            if (sourceStyles.Exists && targetStyles.Exists) {
                OfficeXmlNode targetDefaults = targetStyles.Child(W, "docDefaults");
                bool sameDefaultParagraphStyle = HaveSameDefaultParagraphStyle(sourceStyles, targetStyles, editedStyleIds);
                if (sameDefaultParagraphStyle) KeepInsertedListSpacing(sourceMain, targetMain, sourceDefaults, targetDefaults);
                WordDocumentMerge.MergeOwnedNamespaces(sourceStyles, targetStyles);
                TrackStyleChanges(target, sourceStyles, targetStyles, editedStyleIds, sameDefaultParagraphStyle, options);
                KeepSourceTableStyleText(sourceStyles, targetStyles, editedStyleIds);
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
            OfficeXmlNode sourceCompat = sourceSettings.Child(W, "compat");
            // An edited document without a settings part still needs the ones the original has.
            WordPartView? targetSettingsPart = sourceCompat.Exists || SourceLayoutSettings.Any(name => sourceSettings.Child(W, name).Exists)
                ? targetMain.EnsureSettingsPart() : targetMain.FirstPart(WordPackageView.SettingsRelationshipType);
            OfficeXmlNode targetSettings = targetSettingsPart?.RootNamed(W, "settings") ?? default;
            // An original without compatibility options keeps the edited document's: Word reads such a document in its
            // Word 2007 layout, which Word for Mac fails to render for some redlined text boxes.
            if (sourceCompat.Exists && targetSettings.Exists) {
                WordSettingsXml.SetChild(targetSettings, ImportWordDiffElement(targetSettings, sourceCompat), WordSettingsXml.SettingsOrder);
            }

            KeepSourceLayoutSettings(sourceSettings, targetSettings);
            KeepSourceFonts(sourceMain, targetMain);

            // Only between parts written alike: a theme read from a strict document keeps its own namespaces.
            WordPartView? sourceTheme = sourceMain.FirstPart(WordPackageView.ThemeRelationshipType);
            WordPartView? targetTheme = targetMain.FirstPart(WordPackageView.ThemeRelationshipType);
            // Without a theme part Word shows theme fonts in its own current ones.
            if (targetTheme == null && sourceTheme != null && sourceTheme.Root.NamespaceUri == TransitionalDrawingNamespace) targetTheme = targetMain.AddThemePart();
            if (sourceTheme != null && targetTheme != null && sourceTheme.Root.Exists && targetTheme.Root.Exists &&
                sourceTheme.Root.NamespaceUri == targetTheme.Root.NamespaceUri && sourceTheme.Root.LocalName == targetTheme.Root.LocalName) {
                targetTheme.ReplaceContent(sourceTheme.ReadBytes());
                if (sourceTheme.Relationships.Count > 0) {
                    RedlineStories.CopyStoryRelationships(targetTheme.Root, sourceTheme, targetTheme);
                }
            }
        }

        private const string TransitionalDrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";

        /// <summary>
        /// Adds the original's fonts the edited document doesn't list. Their description picks the font shown in place of a
        /// missing one. Embedded font files stay behind.
        /// </summary>
        private static void KeepSourceFonts(WordPartView sourceMain, WordPartView targetMain) {
            OfficeXmlNode source = sourceMain.FirstPart(WordPackageView.FontTableRelationshipType)?.RootNamed(W, "fonts") ?? default;
            if (source.IsNone || source.Child(W, "font").IsNone) return;
            OfficeXmlNode target = targetMain.EnsureFontTablePart().RootNamed(W, "fonts");
            if (target.IsNone) return;
            var listed = new HashSet<string>(target.Children(W, "font").ToList().Select(font => font.Attribute(W, "name")).OfType<string>(), StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode font in source.Children(W, "font").ToList()) {
                if (font.Attribute(W, "name") is not { Length: > 0 } name || !listed.Add(name)) continue;
                OfficeXmlNode copy = ImportWordDiffElement(target, font);
                foreach (string embedded in new[] { "embedRegular", "embedBold", "embedItalic", "embedBoldItalic" }) copy.RemoveChildren(W, embedded);
                target.Append(copy);
            }
        }

        // Settings that move text or go with the theme, which Word's compare takes from the original.
        private static readonly string[] SourceLayoutSettings = {
            "defaultTabStop", "characterSpacingControl", "autoHyphenation", "consecutiveHyphenLimit", "hyphenationZone", "doNotHyphenateCaps",
            "bordersDoNotSurroundHeader", "bordersDoNotSurroundFooter", "noLineBreaksAfter", "noLineBreaksBefore", "strictFirstAndLastChars",
            "noPunctuationKerning", "drawingGridHorizontalSpacing", "drawingGridVerticalSpacing", "themeFontLang", "clrSchemeMapping"
        };

        private static void KeepSourceLayoutSettings(OfficeXmlNode sourceSettings, OfficeXmlNode targetSettings) {
            if (sourceSettings.IsNone || targetSettings.IsNone) return;
            foreach (string name in SourceLayoutSettings) {
                targetSettings.RemoveChildren(W, name);
                foreach (OfficeXmlNode setting in sourceSettings.Children(W, name).ToList()) {
                    targetSettings.InsertOrdered(ImportWordDiffElement(targetSettings, setting), WordSettingsXml.SettingsOrder);
                }
            }
        }

        /// <summary>
        /// Gives the table styles both documents define the original's paragraph and run settings, as Word's compare does:
        /// a table style has no tracked change to give them back when the changes are rejected.
        /// </summary>
        private static void KeepSourceTableStyleText(OfficeXmlNode sourceStyles, OfficeXmlNode targetStyles, HashSet<string> editedStyleIds) {
            Dictionary<string, OfficeXmlNode> original = sourceStyles.Children(W, "style").ToList()
                .Where(style => style.Attribute(W, "type") == "table" && StyleNameKey(style) != null)
                .GroupBy(style => StyleNameKey(style)!, StringComparer.Ordinal).ToDictionary(group => group.Key, group => group.First(), StringComparer.Ordinal);
            foreach (OfficeXmlNode style in targetStyles.Children(W, "style").ToList()) {
                if (style.Attribute(W, "type") != "table" || !editedStyleIds.Contains(style.Attribute(W, "styleId") ?? string.Empty) ||
                    StyleNameKey(style) is not { } key || !original.TryGetValue(key, out OfficeXmlNode match)) continue;
                foreach (string name in StylePropertyNames) {
                    OfficeXmlNode properties = match.Child(W, name);
                    if (HaveSameSettings(properties, style.Child(W, name))) continue;
                    style.RemoveChildren(W, name);
                    if (properties.Exists) style.InsertOrdered(ImportWordDiffElement(style, properties), WStyleView.Order);
                }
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

        // A list inserted into a document with looser defaults must keep its original single
        // spacing. Leave explicit spacing on the paragraph, its style or its level in control.
        private static void KeepInsertedListSpacing(WordPartView original, WordPartView main, OfficeXmlNode sourceDefaults, OfficeXmlNode targetDefaults) {
            static OfficeXmlNode Spacing(OfficeXmlNode defaults) =>
                defaults.Child(W, "pPrDefault").Child(W, "pPr").Child(W, "spacing");

            OfficeXmlNode source = Spacing(sourceDefaults);
            if (!source.Exists || Spacing(targetDefaults).Exists) return;
            // Limit this to new lists. Existing lists can continue the original numbering
            // and take their formatting from its levels.
            if (BodyOf(original).Children(W, "p").ToList().Any(p => p.Child(W, "pPr").Child(W, "numPr").Exists)) return;
            foreach (OfficeXmlNode paragraph in BodyOf(main).Children(W, "p")) {
                OfficeXmlNode properties = paragraph.Child(W, "pPr");
                if (!properties.Child(W, "numPr").Exists || properties.Child(W, "spacing").Exists ||
                    !properties.Child(W, "rPr").Child(W, "ins").Exists) continue;

                OfficeXmlNode level = GetEffectiveFormattingContext(main).NumberingLevel(paragraph);
                if (level.IsNone || level.Child(W, "pPr").Child(W, "spacing").Exists) continue;
                var inherited = new List<OfficeXmlNode>();
                MergeStyleProperties(inherited, GetComparisonStyles(main), "paragraph", GetParagraphStyleId(paragraph),
                    "pPr", node => node.Is(W, "spacing"), new HashSet<string>(StringComparer.Ordinal));
                if (inherited.Count != 0) continue;

                OfficeXmlNode spacing = properties.CreateElement(W, "spacing");
                if (source.Attribute(W, "before") != null) spacing.SetAttribute(W, "before", "0");
                spacing.SetAttribute(W, "after", "0");
                spacing.SetAttribute(W, "line", "240");
                spacing.SetAttribute(W, "lineRule", "auto");
                properties.InsertOrdered(spacing, WPPrView.Order);
            }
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

        /// <summary>
        /// Whether the default paragraph style keeps the original's look. It does when both documents give it the same settings of
        /// its own and base it on the same style, whatever their document defaults say; a document without that style counts as
        /// having one without settings.
        /// </summary>
        private static bool HaveSameDefaultParagraphStyle(OfficeXmlNode sourceStyles, OfficeXmlNode targetStyles, HashSet<string> editedStyleIds) {
            OfficeXmlNode original = DefaultParagraphStyle(sourceStyles);
            OfficeXmlNode edited = targetStyles.Children(W, "style").ToList()
                .FirstOrDefault(style => IsDefaultParagraphStyle(style) && editedStyleIds.Contains(style.Attribute(W, "styleId") ?? string.Empty));
            if (original.IsNone) return edited.IsNone;
            // A language only the original names isn't a change of the edited document's style.
            bool ignoreLanguage = edited.Child(W, "rPr").Child(W, "lang").IsNone;
            return BaseName(sourceStyles, original) == BaseName(targetStyles, edited) && Settings(original) == Settings(edited);

            // By name, as the same style can have another id in the other document.
            static string? BaseName(OfficeXmlNode styles, OfficeXmlNode style) {
                if (style.Child(W, "basedOn").Attribute(W, "val") is not { Length: > 0 } id) return null;
                OfficeXmlNode parent = styles.Children(W, "style").ToList().FirstOrDefault(candidate => candidate.Attribute(W, "styleId") == id);
                return parent.Exists && StyleType(parent) == "paragraph" ? StyleNameKey(parent) ?? "id\n" + id : null;
            }

            string Settings(OfficeXmlNode style) {
                string paragraph = Markup(style.Child(W, "pPr")), run = Markup(style.Child(W, "rPr"));
                return paragraph + "|" + run;
            }
            // The settings as names, attributes and text, without the revision-save ids Word stamps on them.
            string Markup(OfficeXmlNode properties) {
                var text = new System.Text.StringBuilder();
                foreach (OfficeXmlNode child in properties.Elements()) {
                    if (ignoreLanguage && child.Is(W, "lang") || child.Is(W, "pPrChange") || child.Is(W, "rPrChange")) continue;
                    Append(child);
                }
                return text.ToString();

                void Append(OfficeXmlNode element) {
                    text.Append('<').Append(element.NamespaceUri).Append(':').Append(element.LocalName);
                    foreach (OfficeXmlAttribute attribute in element.Attributes()
                                 .Where(attribute => attribute.NamespaceUri != "http://www.w3.org/2000/xmlns/" && !attribute.LocalName.StartsWith("rsid", StringComparison.Ordinal))
                                 .OrderBy(attribute => attribute.NamespaceUri + ":" + attribute.LocalName, StringComparer.Ordinal)) {
                        text.Append(' ').Append(attribute.NamespaceUri).Append(':').Append(attribute.LocalName).Append('=').Append(attribute.Value);
                    }
                    text.Append('>');
                    foreach (OfficeXmlNode child in element.Elements()) Append(child);
                    text.Append("</>");
                }
            }
        }

        /// <summary>
        /// The style of paragraphs that name none: the one marked as the default or, as Word reads a document without one, the
        /// paragraph style named Normal.
        /// </summary>
        private static OfficeXmlNode DefaultParagraphStyle(OfficeXmlNode styles) {
            List<OfficeXmlNode> paragraphStyles = styles.Children(W, "style").ToList().Where(style => StyleType(style) == "paragraph").ToList();
            OfficeXmlNode marked = paragraphStyles.FirstOrDefault(IsDefaultParagraphStyle);
            return marked.Exists ? marked : paragraphStyles.FirstOrDefault(style => StyleNameKey(style) == "paragraph\nnormal");
        }

        /// <summary>Marks a paragraph style named Normal as the default when the document marks none.</summary>
        private static void MarkDefaultParagraphStyle(OfficeXmlNode styles) {
            OfficeXmlNode style = DefaultParagraphStyle(styles);
            if (style.Exists && !IsDefaultParagraphStyle(style)) style.SetAttribute(W, "default", "1");
        }

        /// <summary>
        /// Copies into the redline's styles the source definitions of styles its stories use and it doesn't define, with
        /// the styles they are based on or linked to, and the lists their paragraph properties name.
        /// </summary>
        private static void CarryStyles(WordPackageView source, WordPackageView target) {
            if (source.Main is not { } sourceMain || target.Main is not { } targetMain) return;
            OfficeXmlNode sourceStyles = StylesOf(sourceMain);
            OfficeXmlNode targetStyles = StylesOf(targetMain);
            if (sourceStyles.IsNone || targetStyles.IsNone) return;
            MarkDefaultParagraphStyle(targetStyles);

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

            // Redirecting a style can take away the list a removed paragraph had: the original's style, or one in its
            // basedOn chain, numbered it while the edited document's style of the same name doesn't. Its effective list
            // and level, resolved as Word does through the chain and the levels linked to its styles, are found before
            // the redirect and pinned where the redirect happens, with the list carried; the edited document's styles
            // are left alone.
            var sourceLists = new WordListNumberingResolver.StyleCatalog(sourceMain, NumberingRoot(sourceMain));
            var targetLists = new WordListNumberingResolver.StyleCatalog(targetMain, NumberingRoot(targetMain));
            bool SourceNumbering(OfficeXmlNode paragraph, out WordListNumberingResolver.ResolvedNumbering numbering) =>
                ResolveInSource(paragraph, out numbering);
            // A list that got another number in the redline is looked up under the number the source uses.
            bool ResolveInSource(OfficeXmlNode paragraph, out WordListNumberingResolver.ResolvedNumbering numbering) {
                OfficeXmlNode number = paragraph.Child(W, "pPr").Child(W, "numPr").Child(W, "numId");
                string? redlineId = number.Attribute(W, "val");
                string? sourceId = redlineId == null ? null : NumberingCarriedInto(target)?.SourceNumber(redlineId) ?? redlineId;
                if (sourceId != redlineId) number.SetAttribute(W, "val", sourceId!);
                bool resolved = WordListNumberingResolver.TryResolve(paragraph, sourceLists, out numbering);
                if (sourceId != redlineId) number.SetAttribute(W, "val", redlineId!);
                return resolved;
            }
            // Whether the edited document's styles give the paragraph the list and level it had. A paragraph or carried
            // style that names its own list keeps it, so only its level, which may have come from the style, is compared;
            // otherwise any numbering from the edited document's style stands.
            bool TargetKeeps(OfficeXmlNode paragraph, bool ownList, WordListNumberingResolver.ResolvedNumbering numbering) =>
                WordListNumberingResolver.TryResolve(paragraph, targetLists, out WordListNumberingResolver.ResolvedNumbering resolved) &&
                (!ownList || resolved.Level == numbering.Level);
            void PinNumbering(OfficeXmlNode properties, WordListNumberingResolver.ResolvedNumbering numbering) {
                if (CarryNumbering(target, numbering.NumberId.ToString(CultureInfo.InvariantCulture)) is not { } numId) return;
                properties.Child(W, "numPr").Remove();
                OfficeXmlNode pinned = properties.CreateElement(W, "numPr");
                pinned.Append(properties.CreateElement(W, "ilvl")).SetAttribute(W, "val", numbering.Level.ToString(CultureInfo.InvariantCulture));
                pinned.Append(properties.CreateElement(W, "numId")).SetAttribute(W, "val", numId);
                properties.InsertOrdered(pinned, ParagraphDefaultsOrder);
            }
            // A paragraph that names only a style, to resolve what that style gives.
            OfficeXmlNode StyledParagraph(string styleId) {
                OfficeXmlNode paragraph = targetStyles.CreateElement(W, "p");
                paragraph.Append(targetStyles.CreateElement(W, "pPr")).Append(targetStyles.CreateElement(W, "pStyle")).SetAttribute(W, "val", styleId);
                return paragraph;
            }
            // A removed paragraph whose own style is redirected.
            void RedirectParagraphStyle(OfficeXmlNode reference, string targetId) {
                OfficeXmlNode paragraph = reference.Parent.Parent;
                WordListNumberingResolver.ResolvedNumbering numbering = default;
                bool numbered = reference.Parent.Is(W, "pPr") && paragraph.Is(W, "p") && SourceNumbering(paragraph, out numbering);
                bool ownList = reference.Parent.Child(W, "numPr").Child(W, "numId").Exists;
                reference.SetAttribute(W, "val", targetId);
                if (numbered && !TargetKeeps(paragraph, ownList, numbering)) PinNumbering(reference.Parent, numbering);
            }
            // A carried paragraph style whose base is redirected.
            void RedirectBaseStyle(OfficeXmlNode copy, string sourceId, string targetId) {
                // The level a style gives comes from its whole chain, a level linked to its base included, even when the
                // style names its own list and level.
                WordListNumberingResolver.ResolvedNumbering numbering = default;
                bool ownList = copy.Child(W, "pPr").Child(W, "numPr").Child(W, "numId").Exists;
                bool numbered = copy.Attribute(W, "type") is null or "paragraph" && SourceNumbering(StyledParagraph(sourceId), out numbering);
                copy.Child(W, "basedOn").SetAttribute(W, "val", targetId);
                // A style naming its own list takes its level from the original's chain; the edited base can't give it.
                if (!numbered || !ownList && TargetKeeps(StyledParagraph(targetId), false, numbering)) return;
                OfficeXmlNode properties = copy.Child(W, "pPr");
                if (properties.IsNone) properties = copy.InsertOrdered(copy.CreateElement(W, "pPr"), WStyleView.Order);
                PinNumbering(properties, numbering);
            }

            var pending = new Queue<string>();
            void CarryReferences(OfficeXmlNode root) {
                foreach (OfficeXmlNode reference in root.DescendantElements(excludeUnknownContent: false)
                             .Where(element => element.NamespaceId == W && element.LocalName is "pStyle" or "rStyle" or "tblStyle").ToList()) {
                    if (reference.Attribute(W, "val") is not { Length: > 0 } id || defined.Contains(id)) continue;
                    if (SameNamedTargetStyle(id) is { } targetId) {
                        // A carried list's level linked to a redirected style drops the link: the removed paragraphs have
                        // their level pinned, and linking the edited document's style would number its own paragraphs.
                        if (reference.Parent.Is(W, "lvl")) reference.Remove();
                        else if (reference.LocalName == "pStyle") RedirectParagraphStyle(reference, targetId);
                        else reference.SetAttribute(W, "val", targetId);
                    } else {
                        pending.Enqueue(id);
                    }
                }
            }
            IEnumerable<OfficeXmlNode> roots = new[] { targetMain.Root }
                .Concat(StyledStoryRelationshipTypes.SelectMany(type => targetMain.Parts(type)).Select(part => part.Root));
            foreach (OfficeXmlNode root in roots) CarryReferences(root);
            // A list copied from the source names the styles its levels belong to: a carried style keeps its link, one
            // redirected to the edited document's style loses it. The redline's own lists are left alone.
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
                CarryNumberingReference(NumberingCarriedInto(target), copy.Child(W, "pPr"));
                targetStyles.Append(copy);
                foreach (string related in new[] { "basedOn", "link", "next" }) {
                    if (copy.Child(W, related).Attribute(W, "val") is { Length: > 0 } relatedId && !defined.Contains(relatedId)) {
                        // A following style the source lacks too is only a hint for typing: drop it rather than name nothing.
                        if (related == "next" && !sourceById.ContainsKey(relatedId)) copy.Child(W, related).Remove();
                        else if (SameNamedTargetStyle(relatedId) is { } targetId) {
                            if (related == "basedOn") RedirectBaseStyle(copy, id, targetId);
                            else copy.Child(W, related).SetAttribute(W, "val", targetId);
                        }
                        else pending.Enqueue(relatedId);
                    }
                }
                // Lists carried for this style, its own or one pinned when its base was redirected, name styles too.
                CarryListReferences();
            }
        }

        // A style's type and name, without case as Word reads the names of its built-in styles.
        private static string? StyleNameKey(OfficeXmlNode style) =>
            style.Child(W, "name").Attribute(W, "val") is { Length: > 0 } name ? (style.Attribute(W, "type") ?? "paragraph") + "\n" + name.ToLowerInvariant() : null;

        private static IEnumerable<string> StyleIds(OfficeXmlNode styles) =>
            styles.Children(W, "style").ToList().Select(style => style.Attribute(W, "styleId")).OfType<string>();
    }
}
