using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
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
        if (_ownedModel is { } model) {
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

        var sdkMain = (MainDocumentPart)main.SdkPart!;
        ThemePart part = sdkMain.ThemePart ?? sdkMain.AddNewPart<ThemePart>();
        if (part.Theme == null) GenerateThemePart1Content(part);
        return package.SdkPart(part);
    }

    internal string CopyThemeImage(WordPartView target, WordPartView image) {
        string contentType = image.ContentType ?? throw new InvalidDataException("The theme image has no content type.");
        if (_ownedModel is { } model) {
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

        var part = (ThemePart)target.SdkPart!;
        ImagePart copied = part.AddImagePart(contentType);
        using (Stream content = image.OpenRead()) copied.FeedData(content);
        return part.GetIdOfPart(copied);
    }

    internal void ReplaceThemeRoot(WordPartView target, OfficeXmlNode root) {
        if (target.SdkPart is ThemePart part) {
            part.Theme = root.SdkElement as A.Theme ?? new A.Theme(Encoding.UTF8.GetString(root.OuterXml()));
        } else if (_ownedModel is { } model) {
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
