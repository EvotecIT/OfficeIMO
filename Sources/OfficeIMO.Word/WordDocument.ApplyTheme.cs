using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>
    /// Restyles the current document with the shared theme while retaining content, semantic emphasis,
    /// fields, relationships, table sizing and section geometry. Typography and cell padding can change pagination.
    /// </summary>
    /// <param name="theme">The visual theme to apply explicitly.</param>
    /// <returns>The current editable document.</returns>
    public WordDocument ApplyTheme(OfficeTheme theme) {
        ArgumentNullException.ThrowIfNull(theme);
        if (_disposed) throw new ObjectDisposedException(nameof(WordDocument));
        if (FileOpenAccess == FileAccess.Read) throw new InvalidOperationException("A read-only document cannot be themed.");
        WordPartView main = WordPackageView.For(this).Main ?? throw new InvalidOperationException("The document has no main part.");
        if (_ownedModel is { } model) WordOwnedEdits.PrepareBodyEdit(model);
        OfficeXmlNode sourceStyles = GetStyleDefinitionsRoot();
        OfficeXmlNode fonts = main.FirstPart(WordPackageView.FontTableRelationshipType)?.RootNamed(W, "fonts") ?? default;
        OfficeXmlNode fontScheme = main.FirstPart(WordPackageView.ThemeRelationshipType)?.Root
            .Child(A, "themeElements").Child(A, "fontScheme") ?? default;
        IEnumerable<OfficeXmlNode> roots = WordFieldInventory.EnumerateFieldRoots(main).Select(story => story.Root);
        OfficeXmlNode comments = main.FirstPart(WordPackageView.CommentsRelationshipType)?.RootNamed(W, "comments") ?? default;
        if (comments.Exists) roots = roots.Concat(new[] { comments });
        OfficeXmlNode[] stories = roots.ToArray();
        var appearances = new Dictionary<ThemeTextRole, OfficeXmlNode>();
        OfficeXmlNode context = OfficeXmlNode.None.CreateElement(W, "styles");
        Dictionary<OfficeXmlNode, AppliedThemeBold> boldByRun = ResolveAppliedThemeBold();

        using IDisposable formattingScope = WordRunFormatting.BeginConversionScope();
        // Resolve authored roles and fonts before changing document defaults or the native font scheme.
        foreach (OfficeXmlNode root in stories) {
            OfficeXmlNode[] paragraphs = root.DescendantElements(excludeUnknownContent: true).Where(node => node.Is(W, "p")).ToArray();
            foreach (OfficeXmlNode paragraph in paragraphs) {
                if (paragraph.Ancestors().Any(note => note.NamespaceId == W && (note.LocalName is "footnote" or "endnote") &&
                        note.WAttr("type") is { } type && type != "normal")) continue;
                ThemeTextRole role = ResolveThemeRole(paragraph, sourceStyles, root.Is(W, "ftr"));
                if (!appearances.TryGetValue(role, out OfficeXmlNode appearance)) {
                    appearance = CreateThemeAppearance(context, role, theme);
                    appearances.Add(role, appearance);
                }
                ApplyThemeParagraph(paragraph, role, appearance, theme);
                foreach (OfficeXmlNode run in paragraph.DescendantElements(excludeUnknownContent: true)
                    .Where(node => node.Is(W, "r") && node.Ancestor(W, "p") == paragraph).ToArray()) {
                    if (!run.Elements().Any(child => child.NamespaceId == W && child.LocalName is "t" or "sym" or "tab")) continue;
                    boldByRun.TryGetValue(run, out AppliedThemeBold prior);
                    AppliedThemeBold owned = ApplyThemeRun(paragraph, run, role, appearance, sourceStyles, fonts, fontScheme, theme, prior);
                    if (owned.Latin.HasValue || owned.Complex.HasValue) boldByRun[TrackRetainedNode(run)] = owned;
                    else boldByRun.Remove(run);
                }
            }
        }
        foreach (OfficeXmlNode table in stories.SelectMany(root => root.DescendantElements(excludeUnknownContent: true))
            .Where(node => node.Is(W, "tbl")).ToArray()) ApplyThemeTable(table, sourceStyles, theme);
        _appliedThemeBold = boldByRun;

        OfficeXmlNode styles = sourceStyles.Exists ? sourceStyles : GetStyleDefinitionsRoot(create: true);
        WordThemeDefaults.ApplyCreationTypography(styles, theme);
        ApplyCreationDefaults(styles, EnsureThemePart().Root, theme, useRoleFormatting: true);
        _creationTheme = theme;
        ResetCreationPageBackground();
        MarkStyleDefinitionsEdited();
        MarkThemeEdited();
        return this;
    }

    private enum ThemeTextRole { Body, Heading1, Heading2, Heading3, Heading4, Heading5, Heading6, Heading7, Heading8, Heading9, Title, Subtitle, Code, Table, TableHeader, Footer }

    private static ThemeTextRole ResolveThemeRole(OfficeXmlNode paragraph, OfficeXmlNode styles, bool footer) {
        OfficeXmlNode cell = paragraph.Ancestor(W, "tc");
        ThemeTextRole context = cell.Exists
            ? IsThemeHeaderCell(cell, styles) ? ThemeTextRole.TableHeader : ThemeTextRole.Table
            : footer ? ThemeTextRole.Footer : ThemeTextRole.Body;
        return ResolveAuthoredParagraphRole(paragraph, styles) ?? context;
    }

    private static ThemeTextRole? ResolveAuthoredParagraphRole(OfficeXmlNode paragraph, OfficeXmlNode styles) {
        OfficeXmlNode paragraphProperties = paragraph.WChild("pPr");
        if (paragraphProperties.WChild("outlineLvl").WInt32("val") is int directOutline)
            return directOutline >= 0 && directOutline <= 8 ? (ThemeTextRole)(directOutline + 1) : null;
        string? styleId = paragraphProperties.WChild("pStyle").WVal();
        OfficeXmlNode[] chain = WordRunFormatting.GetStyleChain(styles, styleId, "paragraph").ToArray();
        // A style the document does not define takes the default paragraph style, but a built-in one keeps its role.
        if (chain.Length == 0 || styleId != null && chain[0].WAttr("styleId") != styleId) {
            if (styleId == "Title") return ThemeTextRole.Title;
            if (styleId == "Subtitle") return ThemeTextRole.Subtitle;
            if (styleId == "OfficeIMOCodeBlock") return ThemeTextRole.Code;
            if (WordThemeDefaults.TryHeadingLevel(styleId, out int level)) return (ThemeTextRole)level;
        }
        foreach (OfficeXmlNode style in chain) {
            // Built-in styles are classified by name, so localized identifiers such as Titre1 keep their role.
            string? id = BuiltInThemeStyleId(style) ?? style.WAttr("styleId");
            if (id == "Title") return ThemeTextRole.Title;
            if (id == "Subtitle") return ThemeTextRole.Subtitle;
            if (id == "OfficeIMOCodeBlock") return ThemeTextRole.Code;
            if (style.WChild("pPr").WChild("outlineLvl").WInt32("val") is int outline)
                return outline >= 0 && outline <= 8 ? (ThemeTextRole)(outline + 1) : null;
            if (WordThemeDefaults.TryHeadingLevel(id, out int level)) return (ThemeTextRole)level;
        }
        return null;
    }

    private static string? BuiltInThemeStyleId(OfficeXmlNode style) =>
        WordBuiltInStyleNames.Classify(style.WAttr("styleId"), style.WChild("name").WVal(), style.WAttr("type"));

    private static OfficeXmlNode CreateThemeAppearance(OfficeXmlNode context, ThemeTextRole role, OfficeTheme theme) {
        if (role >= ThemeTextRole.Heading1 && role <= ThemeTextRole.Heading9)
            return WordThemeDefaults.CreateHeading(context, (int)role, theme);
        if (role == ThemeTextRole.Title) return WordThemeDefaults.CreateTitle(context, theme);
        if (role == ThemeTextRole.Subtitle) return WordThemeDefaults.CreateSubtitle(context, theme);
        if (role == ThemeTextRole.Table || role == ThemeTextRole.TableHeader)
            return WordThemeDefaults.CreateTableTextStyle(context, theme, role == ThemeTextRole.TableHeader);
        OfficeXmlNode body = WordThemeDefaults.CreateBody(context, theme);
        if (role == ThemeTextRole.Footer) {
            OfficeXmlNode run = body.WChild("rPr");
            WordXmlEdits.ReplaceChild(run, "color", WRPrView.Order, theme.Footer.Color.Resolve(theme).ToRgbHex());
            string size = WordThemeDefaults.HalfPoints(theme.Footer.FontSize);
            WordXmlEdits.ReplaceChild(run, "sz", WRPrView.Order, size);
            WordXmlEdits.ReplaceChild(run, "szCs", WRPrView.Order, size);
        }
        return body;
    }

    private static void SetThemeVisualChild(OfficeXmlNode root, OfficeXmlNode value) {
        OfficeXmlChildOrder order = root.LocalName switch {
            "rPr" => WRPrView.Order,
            "pPr" => WPPrView.Order,
            "tblPr" => WTblPrView.Order,
            _ => throw new InvalidOperationException("The element does not hold theme formatting.")
        };
        WordThemeDefaults.SetVisualChild(root, value, order);
    }

    private static void SetThemeShading(OfficeXmlNode properties, OfficeXmlChildOrder order, string fill) {
        OfficeXmlNode shading = WordXmlEdits.ReplaceChildPreservingMarkup(properties, "shd", order, "clear");
        shading.SetAttribute(W, "color", "auto");
        shading.SetAttribute(W, "fill", fill);
    }
}
