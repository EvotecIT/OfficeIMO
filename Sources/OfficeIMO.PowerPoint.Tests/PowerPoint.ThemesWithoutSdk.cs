using System.Text;
using System.Xml.Linq;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>
/// Theme colours, fonts and names persist in the presentation's theme parts.
/// </summary>
public class PowerPointThemesWithoutSdkTests {
    [Fact]
    public void ThemeEditsPersistOnTheSelectedMasters() {
        byte[] edited;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeck()))) {
            Edit(presentation);
            edited = presentation.ToBytes();
        }

        using var loaded = PowerPointDocument.Load(new MemoryStream(edited));
        Assert.Equal("Brand", loaded.ThemeName);
        PowerPointPackageFixture.Inspect(loaded, package => Assert.Equal("Brand family",
            package.PresentationPart!.SlideMasterParts.ElementAt(1).ThemePart!.Theme.Name!.Value));
        Assert.Equal("1F4E79", loaded.GetThemeColor(OfficeColorRole.Accent1, 0)?.ToRgbHex());
        Assert.Equal("70AD47", loaded.GetThemeColor(OfficeColorRole.Accent6, 0)?.ToRgbHex());
        Assert.Equal("70AD47", loaded.GetThemeColor(OfficeColorRole.Accent6, 1)?.ToRgbHex());
        Assert.Equal("Segoe UI Semibold", loaded.GetThemeFonts(0).MajorLatin);
        Assert.Equal("Aptos Display", loaded.GetThemeFonts(1).MajorLatin);
    }

    [Fact]
    public void AThemeFontGetsTheClassificationOfAKnownTypeface() {
        byte[] saved;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeck()))) {
            presentation.ThemeLatinFonts("Arial", "Times New Roman");
            saved = presentation.ToBytes();
        }

        string theme = PackageEntries.ReadText(saved, "ppt/theme/theme1.xml");
        Assert.Contains("<a:latin typeface=\"Arial\" panose=\"020B0604020202020204\"", theme);
        Assert.Contains("<a:latin typeface=\"Times New Roman\" panose=\"02020603050405020304\"", theme);
    }

    [Fact]
    public void AMasterWithoutAThemeGetsOneWhenAColourIsSet() {
        byte[] source = WithoutThemeOnSecondMaster(CreateDeck());

        byte[] saved;
        using (var presentation = PowerPointDocument.Load(new MemoryStream(source))) {
            Assert.Null(presentation.GetThemeColor(OfficeColorRole.Accent1, 1)?.ToRgbHex());
            presentation.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("C00000"), 1);
            saved = presentation.ToBytes();
        }

        using var reopened = PowerPointDocument.Load(new MemoryStream(saved));
        Assert.Equal("C00000", reopened.GetThemeColor(OfficeColorRole.Accent1, 1)?.ToRgbHex());
    }

    private static void Edit(PowerPointDocument presentation) {
        presentation.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("1F4E79"));
        presentation.ThemeColors(new Dictionary<OfficeColorRole, OfficeColor> {
            [OfficeColorRole.Hyperlink] = OfficeColor.Parse("0563C1"),
            [OfficeColorRole.FollowedHyperlink] = OfficeColor.Parse("954F72"),
            [OfficeColorRole.TextMuted] = OfficeColor.Parse("44546A")
        });
        presentation.ThemeColorForAllMasters(OfficeColorRole.Accent6, OfficeColor.Parse("70AD47"));
        presentation.ThemeFonts(new PowerPointThemeFontSet("Segoe UI Semibold", "Segoe UI", "Yu Gothic", null, null, "Arial"));
        presentation.ThemeLatinFontsForAllMasters("Aptos Display", "Aptos");
        presentation.ThemeFonts(new PowerPointThemeFontSet("Segoe UI Semibold", null, null, null, null, null));
        presentation.ThemeName("Brand");
        presentation.ThemeNameForAllMasters("Brand family");
        presentation.ThemeName("Brand", 0);
    }

    private static string Describe(PowerPointDocument presentation) {
        var text = new StringBuilder();
        text.Append("Name=").AppendLine(presentation.ThemeName);
        int masters = presentation.SlideMasters.Count;
        for (int index = 0; index < masters; index++) {
            foreach (KeyValuePair<OfficeColorRole, OfficeColor> color in presentation.GetThemeColors(index).OrderBy(pair => pair.Key)) {
                text.Append(index).Append(' ').Append(color.Key).Append('=').AppendLine(color.Value.ToRgbHex());
            }
            PowerPointThemeFontSet fonts = presentation.GetThemeFonts(index);
            text.Append(index).Append(" Major=").Append(fonts.MajorLatin).Append(" Minor=").Append(fonts.MinorLatin)
                .Append(" EA=").Append(fonts.MajorEastAsian).Append('/').Append(fonts.MinorEastAsian)
                .Append(" CS=").Append(fonts.MajorComplexScript).Append('/').AppendLine(fonts.MinorComplexScript);
            text.Append(index).Append(" Latin=").AppendLine(presentation.GetThemeLatinFonts(index).ToString());
        }
        foreach (PowerPointTableStyleInfo style in presentation.TableStyles) {
            text.Append("Table ").Append(style.StyleId).Append(' ').AppendLine(style.Name);
        }
        return text.ToString();
    }

    private static byte[] CreateDeck() {
        using var presentation = PowerPointDocument.Create();
        presentation.AddSlide().AddTextBox("Themed");
        presentation.AddSlideMaster("Second");
        return presentation.ToBytes();
    }

    private static byte[] WithoutThemeOnSecondMaster(byte[] source) =>
        PackageEntries.RewriteXml(source, "ppt/slideMasters/_rels/slideMaster2.xml.rels", root =>
            root.Elements().Where(element => ((string?)element.Attribute("Type"))?.EndsWith("/theme", StringComparison.Ordinal) == true).Remove());
}
