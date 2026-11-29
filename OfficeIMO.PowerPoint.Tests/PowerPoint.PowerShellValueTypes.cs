using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointPowerShellValueTypeTests {
        [Fact]
        public void SlideLayoutTypeIsAClrEnumAndMapsToOpenXml() {
            Assert.True(typeof(PowerPointSlideLayoutType).IsEnum);
            Assert.Equal("tx", PowerPointSlideLayoutType.Text.ToOpenXmlToken());
            Assert.Equal("mediaAndTx", PowerPointSlideLayoutType.MediaAndText.ToOpenXmlToken());

            PowerPointSlideLayoutType[] values = Enum.GetValues(typeof(PowerPointSlideLayoutType))
                .Cast<PowerPointSlideLayoutType>()
                .ToArray();
            Assert.Equal(values.Length, values.Select(value => value.ToOpenXmlToken()).Distinct().Count());
            Assert.All(values, value => {
                Assert.True(PowerPointSlideLayoutTypeTokens.TryParse(value.ToOpenXmlToken(), out var parsed));
                Assert.Equal(value, parsed);
            });
        }

        [Fact]
        public void SlideLayoutMethodsAcceptOfficeIMOType() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);
                int textLayout = presentation.GetLayoutIndex(PowerPointSlideLayoutType.Text);
                PowerPointSlide slide = presentation.AddSlide(PowerPointSlideLayoutType.Text);

                Assert.Equal(textLayout, slide.LayoutIndex);
                Assert.Contains(presentation.GetSlideLayouts(), layout => layout.Type == PowerPointSlideLayoutType.Text);
                slide.SetLayout(PowerPointSlideLayoutType.Blank);
                Assert.Equal(presentation.GetLayoutIndex(PowerPointSlideLayoutType.Blank), slide.LayoutIndex);
            } finally {
                if (File.Exists(filePath)) File.Delete(filePath);
            }
        }
    }
}
