using OfficeIMO.Core.Internal.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public class PowerPointLayoutThemeHelpersTests {
        [Fact]
        public void CanSelectLayoutsByTypeAndName() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);
                int titleOnlyIndex = presentation.GetLayoutIndex(PowerPointSlideLayoutType.TitleOnly);

                PowerPointSlide slide = presentation.AddSlide(PowerPointSlideLayoutType.TitleOnly);
                Assert.Equal(titleOnlyIndex, slide.LayoutIndex);

                int titleSlideIndex = presentation.GetLayoutIndex("Title Slide");
                slide.Layout("Title Slide");
                Assert.Equal(titleSlideIndex, slide.LayoutIndex);
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void ComposedSlidesFollowAChangedTheme() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.Compose(new PowerPointDeckPlan()
                .Add(new PowerPointContentPlanSlide("Opening", []))
                .Add(new PowerPointContentPlanSlide("Options", [
                    new PowerPointLayoutCard("One", "First text"), new PowerPointLayoutCard("Two", "Second text")
                ])), PowerPointCompositionOptions.FromDesign(PowerPointDesignBrief.FromBrand(OfficeColor.Parse("1F4E5F"), "theme", "report").CreateDesign()));

            Assert.Equal(OfficeColor.Accent1, presentation.Slides[0].BackgroundColor);
            PowerPointTextBox body = presentation.Slides[1].TextBoxes.Single(box => box.Text.Contains("First text"));
            Assert.Equal(OfficeColor.TextMuted, body.Paragraphs.SelectMany(paragraph => paragraph.Runs).Last().Color);
        }

        [Fact]
        public void CanSetThemeColorsAndFonts() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    presentation.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("FF0000"));
                    presentation.ThemeLatinFonts("Aptos", "Calibri");
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    SlideMasterPart master = document.PresentationPart!.SlideMasterParts.First();
                    A.ColorScheme? scheme = master.ThemePart?.Theme?.ThemeElements?.ColorScheme;
                    Assert.NotNull(scheme);

                    string? accent1 = scheme!.GetFirstChild<A.Accent1Color>()
                        ?.GetFirstChild<A.RgbColorModelHex>()
                        ?.Val?.Value;
                    Assert.Equal("FF0000", accent1);

                    A.FontScheme? fontScheme = master.ThemePart?.Theme?.ThemeElements?.FontScheme;
                    Assert.NotNull(fontScheme);
                    Assert.Equal("Aptos", fontScheme!.MajorFont?.LatinFont?.Typeface);
                    Assert.Equal("Calibri", fontScheme.MinorFont?.LatinFont?.Typeface);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void SetThemeLatinFontsPreservesExistingScriptFontAttributes() {
            string filePath = CreateTempFilePath(".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    presentation.ThemeFonts(new PowerPointThemeFontSet(
                        majorLatin: "Major Latin",
                        minorLatin: "Minor Latin",
                        majorEastAsian: "Major East Asian",
                        minorEastAsian: "Minor East Asian",
                        majorComplexScript: "Major Complex",
                        minorComplexScript: "Minor Complex"));
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, true)) {
                    SlideMasterPart master = document.PresentationPart!.SlideMasterParts.First();
                    A.FontScheme fontScheme = master.ThemePart!.Theme!.ThemeElements!.FontScheme!;
                    A.EastAsianFont eastAsian = fontScheme.MajorFont!.EastAsianFont!;
                    eastAsian.Panose = "020B0604020202020204";
                    eastAsian.PitchFamily = 34;
                    eastAsian.CharacterSet = 0;

                    A.ComplexScriptFont complexScript = fontScheme.MajorFont.ComplexScriptFont!;
                    complexScript.Panose = "020B0604020202020205";
                    complexScript.PitchFamily = 18;
                    complexScript.CharacterSet = 1;
                    master.ThemePart.Theme.Save();
                }

                using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                    presentation.ThemeLatinFonts("Updated Major Latin", "Updated Minor Latin");
                    presentation.Save();
                    Assert.Empty(presentation.ValidateWithSchema());
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    SlideMasterPart master = document.PresentationPart!.SlideMasterParts.First();
                    A.FontScheme fontScheme = master.ThemePart!.Theme!.ThemeElements!.FontScheme!;

                    Assert.Equal("Updated Major Latin", fontScheme.MajorFont!.LatinFont!.Typeface);
                    A.EastAsianFont eastAsian = fontScheme.MajorFont.EastAsianFont!;
                    Assert.Equal("Major East Asian", eastAsian.Typeface);
                    Assert.Equal("020B0604020202020204", eastAsian.Panose);
                    Assert.Equal(34, eastAsian.PitchFamily);
                    Assert.Equal(0, eastAsian.CharacterSet);

                    A.ComplexScriptFont complexScript = fontScheme.MajorFont.ComplexScriptFont!;
                    Assert.Equal("Major Complex", complexScript.Typeface);
                    Assert.Equal("020B0604020202020205", complexScript.Panose);
                    Assert.Equal(18, complexScript.PitchFamily);
                    Assert.Equal(1, complexScript.CharacterSet);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void ThemeColors_IncludeSystemColorBackedEntries() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);

                // Supply system-backed entries explicitly; their resolved values are the contract.
                const int a = OfficeXmlNamespaces.DrawingML;
                var theme = PowerPointPackageFixture.MasterPart(presentation.RequireLayoutPartRef(0, 0))
                    .RelatedPart(OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "theme");
                var scheme = theme.Root.Child(a, "themeElements").Child(a, "clrScheme");
                var dark = scheme.Child(a, "dk1");
                var light = scheme.Child(a, "lt1");
                dark.FirstChild.Remove();
                dark.Append(PowerPointPackageFixture.ReadNode(new A.SystemColor {
                    Val = A.SystemColorValues.WindowText, LastColor = "000000"
                }));
                light.FirstChild.Remove();
                light.Append(PowerPointPackageFixture.ReadNode(new A.SystemColor {
                    Val = A.SystemColorValues.Window, LastColor = "FFFFFF"
                }));
                theme.MarkEdited();
                presentation.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("156082"));

                IReadOnlyDictionary<OfficeColorRole, OfficeColor> colors = presentation.GetThemeColors();

                // Native system-backed entries resolve their stored fallback colours.
                string text = "000000";
                Assert.Equal(text, presentation.GetThemeColor(OfficeColorRole.Text)?.ToRgbHex());
                Assert.Equal("FFFFFF", presentation.GetThemeColor(OfficeColorRole.Background)?.ToRgbHex());
                Assert.Equal(text, colors[OfficeColorRole.Text].ToRgbHex());
                Assert.Equal("FFFFFF", colors[OfficeColorRole.Background].ToRgbHex());
                Assert.Equal("156082", colors[OfficeColorRole.Accent1].ToRgbHex());
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetThemeFontsAcrossScripts() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    presentation.ThemeFonts(new PowerPointThemeFontSet(
                        majorLatin: "Aptos",
                        minorLatin: "Calibri",
                        majorEastAsian: "MS Mincho",
                        minorEastAsian: "Yu Gothic",
                        majorComplexScript: "Arial",
                        minorComplexScript: "Tahoma"));
                    presentation.Save();
                    Assert.Empty(presentation.ValidateWithSchema());
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    SlideMasterPart master = document.PresentationPart!.SlideMasterParts.First();
                    A.FontScheme? fontScheme = master.ThemePart?.Theme?.ThemeElements?.FontScheme;
                    Assert.NotNull(fontScheme);
                    Assert.Equal("Aptos", fontScheme!.MajorFont?.LatinFont?.Typeface);
                    Assert.Equal("Calibri", fontScheme.MinorFont?.LatinFont?.Typeface);
                    Assert.Equal("MS Mincho", fontScheme.MajorFont?.EastAsianFont?.Typeface);
                    Assert.Equal("Yu Gothic", fontScheme.MinorFont?.EastAsianFont?.Typeface);
                    Assert.Equal("Arial", fontScheme.MajorFont?.ComplexScriptFont?.Typeface);
                    Assert.Equal("Tahoma", fontScheme.MinorFont?.ComplexScriptFont?.Typeface);
                    Assert.IsType<A.LatinFont>(fontScheme.MajorFont!.ChildElements[0]);
                    Assert.IsType<A.EastAsianFont>(fontScheme.MajorFont.ChildElements[1]);
                    Assert.IsType<A.ComplexScriptFont>(fontScheme.MajorFont.ChildElements[2]);
                    Assert.IsType<A.LatinFont>(fontScheme.MinorFont!.ChildElements[0]);
                    Assert.IsType<A.EastAsianFont>(fontScheme.MinorFont.ChildElements[1]);
                    Assert.IsType<A.ComplexScriptFont>(fontScheme.MinorFont.ChildElements[2]);
                }
                using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                    presentation.ThemeFonts(new PowerPointThemeFontSet(null, "Arial", null, null, null, null),
                        keepExistingWhenNull: false);
                    presentation.Save();
                }
                using (PowerPointDocument cleared = PowerPointDocument.Load(filePath)) {
                    Assert.Empty(cleared.ValidateWithSchema());
                    Assert.Equal("Arial", cleared.GetThemeFonts().MinorLatin);
                    Assert.Equal(string.Empty, cleared.GetThemeFonts().MajorLatin);
                    Assert.Equal(string.Empty, cleared.GetThemeFonts().MinorEastAsian);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        private static string CreateTempFilePath(string extension) {
            string path = Path.GetTempFileName();
            File.Delete(path);
            return Path.ChangeExtension(path, extension);
        }
    }
}
