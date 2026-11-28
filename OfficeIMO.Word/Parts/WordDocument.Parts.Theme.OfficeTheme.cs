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

    /// <summary>Projects the selected shared palette and fonts into this document's native theme part.</summary>
    private static void ApplyCreationThemePart(ThemePart part, OfficeTheme theme) {
        A.Theme native = (A.Theme)part.Theme!.CloneNode(true);
        native.Name = theme.Name;
        A.ThemeElements elements = native.ThemeElements!;
        OfficeThemePalette p = theme.Palette;
        string Hex(OfficeColor value) => value.Resolve(theme).ToRgbHex();
        A.RgbColorModelHex Rgb(OfficeColor value) => new A.RgbColorModelHex { Val = Hex(value) };
        elements.ColorScheme = new A.ColorScheme(
            new A.Dark1Color(Rgb(p.Text)), new A.Light1Color(Rgb(p.Background)),
            new A.Dark2Color(Rgb(p.TextMuted)), new A.Light2Color(Rgb(theme.Surfaces.Surface)),
            new A.Accent1Color(Rgb(p.Accent1)), new A.Accent2Color(Rgb(p.Accent2)),
            new A.Accent3Color(Rgb(p.Accent3)), new A.Accent4Color(Rgb(p.Accent4)),
            new A.Accent5Color(Rgb(p.Accent5)), new A.Accent6Color(Rgb(p.Accent6)),
            new A.Hyperlink(Rgb(theme.TextStyle.LinkColor)), new A.FollowedHyperlinkColor(Rgb(p.Accent2))) { Name = theme.Name };
        A.FontScheme fonts = elements.FontScheme!;
        fonts.Name = theme.Name;
        SetCreationFont(fonts.MajorFont!, theme.Fonts.Heading.Family);
        SetCreationFont(fonts.MinorFont!, theme.Fonts.Body.Family);
        part.Theme = native;
    }

    private static void SetCreationFont(OpenXmlCompositeElement fonts, string family) {
        A.LatinFont latin = fonts.GetFirstChild<A.LatinFont>() ?? fonts.PrependChild(new A.LatinFont());
        latin.Typeface = family;
        latin.Panose = null;
        // Empty script defaults defer to the selected family; retain explicit supplemental script fonts.
        if (fonts.GetFirstChild<A.EastAsianFont>() is { } eastAsian) eastAsian.Typeface = family;
        if (fonts.GetFirstChild<A.ComplexScriptFont>() is { } complex) complex.Typeface = family;
    }
}
