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
        /// Copies into the redline's styles the source definitions of styles its stories use and it doesn't define, with
        /// the styles they are based on or linked to, and the lists their paragraph properties name.
        /// </summary>
        /// <summary>
        /// Gives the redline the original document's document defaults, compatibility settings and theme, as Word's compare
        /// does: its result keeps the original's base formatting and shows the edited document's content in it.
        /// </summary>
        private static void KeepSourceBaseFormatting(WordPackageView source, WordPackageView target) {
            if (source.Main is not { } sourceMain || target.Main is not { } targetMain) return;

            OfficeXmlNode sourceStyles = sourceMain.FirstPart(WordPackageView.StylesRelationshipType)?.RootNamed(W, "styles") ?? default;
            OfficeXmlNode targetStyles = targetMain.FirstPart(WordPackageView.StylesRelationshipType)?.RootNamed(W, "styles") ?? default;
            OfficeXmlNode sourceDefaults = sourceStyles.Child(W, "docDefaults");
            if (sourceDefaults.Exists && targetStyles.Exists) {
                OfficeXmlNode copy = ImportWordDiffElement(targetStyles, sourceDefaults);
                OfficeXmlNode targetDefaults = targetStyles.Child(W, "docDefaults");
                if (targetDefaults.Exists) {
                    targetStyles.InsertBefore(copy, targetDefaults);
                    targetDefaults.Remove();
                } else {
                    targetStyles.InsertBefore(copy, targetStyles.FirstChild);
                }
            }

            OfficeXmlNode sourceSettings = sourceMain.FirstPart(WordPackageView.SettingsRelationshipType)?.RootNamed(W, "settings") ?? default;
            OfficeXmlNode targetSettings = targetMain.FirstPart(WordPackageView.SettingsRelationshipType)?.RootNamed(W, "settings") ?? default;
            OfficeXmlNode sourceCompat = sourceSettings.Child(W, "compat");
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

        private static void CarryStyles(WordPackageView source, WordPackageView target) {
            if (source.Main is not { } sourceMain || target.Main is not { } targetMain) return;
            OfficeXmlNode sourceStyles = sourceMain.FirstPart(WordPackageView.StylesRelationshipType)?.RootNamed(W, "styles") ?? default;
            OfficeXmlNode targetStyles = targetMain.FirstPart(WordPackageView.StylesRelationshipType)?.RootNamed(W, "styles") ?? default;
            if (sourceStyles.IsNone || targetStyles.IsNone) return;

            var defined = new HashSet<string>(StyleIds(targetStyles), StringComparer.Ordinal);
            Dictionary<string, OfficeXmlNode> sourceById = sourceStyles.Children(W, "style").ToList()
                .Where(style => style.Attribute(W, "styleId") is { Length: > 0 })
                .GroupBy(style => style.Attribute(W, "styleId")!, StringComparer.Ordinal)
                .ToDictionary(group => group.Key, group => group.First(), StringComparer.Ordinal);

            var pending = new Queue<string>();
            IEnumerable<OfficeXmlNode> roots = new[] { targetMain.Root }
                .Concat(StyledStoryRelationshipTypes.SelectMany(type => targetMain.Parts(type)).Select(part => part.Root));
            foreach (OfficeXmlNode root in roots) {
                foreach (OfficeXmlNode reference in root.DescendantElements(excludeUnknownContent: false)
                             .Where(element => element.NamespaceId == W && element.LocalName is "pStyle" or "rStyle" or "tblStyle")) {
                    if (reference.Attribute(W, "val") is { Length: > 0 } id && !defined.Contains(id)) pending.Enqueue(id);
                }
            }
            if (pending.Count == 0) return;

            WordDocumentMerge.MergeOwnedNamespaces(sourceStyles, targetStyles);
            while (pending.Count > 0) {
                string id = pending.Dequeue();
                if (defined.Contains(id) || !sourceById.TryGetValue(id, out OfficeXmlNode style)) continue;
                defined.Add(id);
                OfficeXmlNode copy = ImportWordDiffElement(targetStyles, style);
                OfficeXmlNode numbering = copy.Child(W, "pPr").Child(W, "numPr");
                if (numbering.Child(W, "numId").Attribute(W, "val") is { } numId && !CarryNumbering(target, numId)) numbering.Remove();
                targetStyles.Append(copy);
                foreach (string related in new[] { "basedOn", "link", "next" }) {
                    if (copy.Child(W, related).Attribute(W, "val") is { Length: > 0 } relatedId && !defined.Contains(relatedId)) {
                        // A following style the source lacks too is only a hint for typing: drop it rather than name nothing.
                        if (related == "next" && !sourceById.ContainsKey(relatedId)) copy.Child(W, related).Remove();
                        else pending.Enqueue(relatedId);
                    }
                }
            }
        }

        private static IEnumerable<string> StyleIds(OfficeXmlNode styles) =>
            styles.Children(W, "style").ToList().Select(style => style.Attribute(W, "styleId")).OfType<string>();
    }
}
