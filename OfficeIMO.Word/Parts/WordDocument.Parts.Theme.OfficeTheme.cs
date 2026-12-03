using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Word;

public partial class WordDocument {
    internal WordPartView EnsureThemePart() {
        WordPackageView package = WordPackageView.For(this);
        WordPartView main = package.Main ?? throw new InvalidOperationException("The document has no main part.");
        if (main.FirstPart(WordPackageView.ThemeRelationshipType) is { } existing && existing.Root.Exists) return existing;
        {
            WordPackageModel model = Model;
            string name = "/word/theme/theme1.xml";
            for (int index = 2; model.Package.PartExists(name); index++) {
                name = "/word/theme/theme" + index.ToString(CultureInfo.InvariantCulture) + ".xml";
            }
            using Stream resource = WordEmbeddedMarkup.OpenDefaultPart("theme.xml");
            using var content = new MemoryStream();
            resource.CopyTo(content);
            model.Package.CreateBinaryPart(name, "application/vnd.openxmlformats-officedocument.theme+xml", content.ToArray());
            model.Package.AddRelationship(main.PartName, WordPackageView.ThemeRelationshipType,
                OfficeOpcPartNames.GetRelativeTarget(main.PartName, name));
            model.MarkChanged();
            return package.OwnedPart(name);
        }
    }

    internal string CopyThemeImage(WordPartView target, WordPartView image) {
        string contentType = image.ContentType ?? throw new InvalidDataException("The theme image has no content type.");
        {
            WordPackageModel model = Model;
            const string stem = "/word/media/image";
            string extension = Path.GetExtension(image.PartName);
            string name = stem + extension;
            for (int index = 2; model.Package.PartExists(name); index++) {
                name = stem + index.ToString(CultureInfo.InvariantCulture) + extension;
            }
            model.Package.CreateBinaryPart(name, contentType, image.ReadBytes());
            model.MarkChanged();
            return model.Package.AddRelationship(target.PartName, WordPackageView.ImageRelationshipType,
                OfficeOpcPartNames.GetRelativeTarget(target.PartName, name));
        }
    }

    internal void ReplaceThemeRoot(WordPartView target, OfficeXmlNode root) {
        if (_ownedModel is { } model) {
            byte[] xml = root.OuterXml();
            model.Package.ReplacePart(target.PartName, xml, xml.Length);
            model.MarkChanged();
        }
    }

    /// <summary>Projects a theme's palette and fonts into a native Word theme.</summary>
    private static void ApplyCreationThemePart(OfficeXmlNode native, OfficeTheme theme) {
        const int A = OfficeXmlNamespaces.DrawingML;
        native.SetAttribute("name", theme.Name);
        OfficeXmlNode elements = native.GetOrAddChild(A, "themeElements", WordTheme.ThemeOrder);
        OfficeXmlNode scheme = elements.GetOrAddChild(A, "clrScheme", WordTheme.ElementsOrder);
        scheme.SetAttribute("name", theme.Name);

        OfficeThemePalette palette = theme.Palette;
        AddColor("dk1", palette.Text);
        AddColor("lt1", palette.Background);
        AddColor("dk2", palette.TextMuted);
        AddColor("lt2", theme.Surfaces.Surface);
        AddColor("accent1", palette.Accent1);
        AddColor("accent2", palette.Accent2);
        AddColor("accent3", palette.Accent3);
        AddColor("accent4", palette.Accent4);
        AddColor("accent5", palette.Accent5);
        AddColor("accent6", palette.Accent6);
        AddColor("hlink", theme.TextStyle.LinkColor);
        AddColor("folHlink", palette.Accent2);

        OfficeXmlNode fonts = elements.Child(A, "fontScheme");
        fonts.SetAttribute("name", theme.Name);
        SetCreationFont(fonts.Child(A, "majorFont"), theme.Fonts.Heading.Family);
        SetCreationFont(fonts.Child(A, "minorFont"), theme.Fonts.Body.Family);

        void AddColor(string token, OfficeColor color) {
            WordTheme.SetSchemeColor(scheme, token, color.Resolve(theme));
        }
    }

    private static void SetCreationFont(OfficeXmlNode fonts, string family) {
        const int A = OfficeXmlNamespaces.DrawingML;
        OfficeXmlNode latin = fonts.GetOrPrependChild(A, "latin");
        latin.SetAttribute("typeface", family);
        latin.RemoveAttribute("panose");
        // Keep explicit supplemental script faces and update the default families in the main slots.
        foreach (string script in new[] { "ea", "cs" }) {
            OfficeXmlNode fallback = fonts.Child(A, script);
            if (fallback.Exists) fallback.SetAttribute("typeface", family);
        }
    }
}
