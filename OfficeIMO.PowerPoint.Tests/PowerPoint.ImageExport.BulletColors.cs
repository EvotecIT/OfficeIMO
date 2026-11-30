using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public partial class PowerPointImageExportTests {
        [Theory]
        [InlineData(false, "Direct")]
        [InlineData(true, "Direct")]
        [InlineData(false, "Theme")]
        [InlineData(true, "Theme")]
        [InlineData(false, "ListStyle")]
        [InlineData(true, "ListStyle")]
        [InlineData(false, "FollowText")]
        [InlineData(true, "FollowText")]
        [InlineData(false, "Reset")]
        [InlineData(true, "Reset")]
        public void SavedBulletColorUsesParagraphInheritanceWithoutRecoloringItsText(bool tableCell, string colorSource) {
            using var presentation = PowerPointDocument.Create();
            presentation.SlideSize.SetSize(OfficeLength.Points(320), OfficeLength.Points(180));
            var slide = presentation.AddSlide();
            PowerPointParagraph paragraph;
            OfficeXmlNode listStyle;
            if (tableCell) {
                var cell = slide.AddTable(1, 1, OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(280), OfficeLength.Points(130)).GetCell(0, 0);
                cell.Text = "Bullet body";
                cell.FontSize = OfficeLength.Points(18);
                cell.Color = OfficeColor.Parse("111111");
                paragraph = cell.Paragraphs[0];
                listStyle = cell.TextListStyleElement;
            } else {
                var box = slide.AddTextBox("Bullet body", OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(280), OfficeLength.Points(130));
                box.FontSize = OfficeLength.Points(18);
                box.Color = OfficeColor.Parse("111111");
                paragraph = box.Paragraphs[0];
                listStyle = box.TextListStyleElement;
            }
            paragraph.SetBullet();
            var green = new A.BulletColor(new A.RgbColorModelHex { Val = "1DA155" });
            if (colorSource == "Theme") {
                var theme = slide.SlidePart.SlideLayoutPart!.SlideMasterPart!.ThemePart!.Theme;
                theme.ThemeElements!.ColorScheme!.Accent1Color = new A.Accent1Color(new A.RgbColorModelHex { Val = "1DA155" });
                theme.Save();
                green = new A.BulletColor(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 });
            }
            if (colorSource is "Direct" or "Theme") paragraph.EditFixtureParagraph(markup => markup.ParagraphProperties!.PrependChild(green));
            if (colorSource is "ListStyle" or "Reset") listStyle.Append(OfficeXmlNode.FromSdk(new A.Level1ParagraphProperties(green)));
            if (colorSource is "FollowText" or "Reset")
                paragraph.EditFixtureParagraph(markup => markup.ParagraphProperties!.PrependChild(new A.BulletColorText()));

            using var saved = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));
            Assert.Empty(saved.ValidateDocument());
            var snapshot = saved.Slides[0].CreateVisualSnapshot();
            AssertNoUnexpectedDiagnostics(snapshot.Diagnostics);
            OfficeColor textColor = OfficeColor.FromRgb(17, 17, 17);
            var bullet = Assert.Single(snapshot.TextSpans, span => span.Text.Contains("\u2022"));
            Assert.Equal(colorSource is "Direct" or "Theme" or "ListStyle" ? OfficeColor.FromRgb(29, 161, 85) : textColor, bullet.Color);
            Assert.Equal(textColor, SingleText(snapshot, "Bullet body").Color);
        }
    }
}
