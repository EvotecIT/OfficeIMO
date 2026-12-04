using DocumentFormat.OpenXml.Drawing;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using Xunit;

namespace OfficeIMO.Tests;

public partial class PowerPoint {
    [Theory]
    [InlineData(true, 204, 210, 216)]
    [InlineData(false, 10, 61, 84)]
    public void ThemeColorResolver_TintAndShadeUseLinearRgbAndPreserveAlpha(bool tint, byte red, byte green, byte blue) {
        var transforms = new RgbColorModelHex { Val = "156082" };
        transforms.Append(tint
            ? (DocumentFormat.OpenXml.OpenXmlElement)new Tint { Val = 40000 }
            : new Shade { Val = 40000 });
        transforms.Append(new AlphaModulation { Val = 50000 });

        OfficeColor actual = OfficeOpenXmlThemeColorResolver.ApplyTransforms(
            OfficeColor.FromRgba(21, 96, 130, 128), PowerPointPackageFixture.ReadNode(transforms));

        Assert.Equal(OfficeColor.FromRgba(red, green, blue, 64), actual);
    }

    [Fact]
    public void ThemeColorResolver_KeepsTintShadeAndAlphaTransformsInSourceOrder() {
        var tintThenShade = new RgbColorModelHex(new Tint { Val = 40000 }, new Shade { Val = 50000 },
            new Alpha { Val = 50000 }, new AlphaModulation { Val = 50000 }) { Val = "156082" };
        var shadeThenTint = new RgbColorModelHex(new Shade { Val = 50000 }, new Tint { Val = 40000 },
            new AlphaModulation { Val = 50000 }, new Alpha { Val = 50000 }) { Val = "156082" };

        Assert.Equal(OfficeColor.FromRgba(149, 154, 158, 64), OfficeOpenXmlThemeColorResolver.ResolveColor(PowerPointPackageFixture.ReadNode(tintThenShade), default));
        Assert.Equal(OfficeColor.FromRgba(204, 207, 210, 128), OfficeOpenXmlThemeColorResolver.ResolveColor(PowerPointPackageFixture.ReadNode(shadeThenTint), default));
    }

    [Theory]
    [InlineData("red", 255, 0, 0)]
    [InlineData("dkBlue", 0, 0, 139)]
    [InlineData("dkGray", 169, 169, 169)]
    [InlineData("ltGoldenrodYellow", 250, 250, 210)]
    [InlineData("medVioletRed", 199, 21, 133)]
    [InlineData("gray", 128, 128, 128)]
    public void ThemeColorResolver_DecodesPresetTokensAndDrawingMlAbbreviations(string token, byte red, byte green, byte blue) {
        var color = new PresetColor(new Alpha { Val = 50000 });
        color.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("val", string.Empty, token));
        Assert.Equal(OfficeColor.FromRgba(red, green, blue, 128),
            OfficeOpenXmlThemeColorResolver.ResolveColor(PowerPointPackageFixture.ReadNode(color), default));
        var scheme = new ColorScheme(new Accent1Color((PresetColor)color.CloneNode(true))) { Name = "Preset theme" };
        Assert.Equal(OfficeColor.FromRgba(red, green, blue, 128),
            OfficeOpenXmlThemeColorResolver.ResolveColor(PowerPointPackageFixture.ReadNode(new SchemeColor { Val = SchemeColorValues.Accent1 }), PowerPointPackageFixture.ReadNode(scheme)));
    }

    [Fact]
    public void ThemeColorResolver_DistinguishesComplementFromChannelInverse() {
        var complement = new RgbColorModelHex(new Complement()) { Val = "336699" };
        var inverse = new RgbColorModelHex(new Inverse()) { Val = "336699" };

        Assert.Equal(OfficeColor.FromRgb(153, 102, 51), OfficeOpenXmlThemeColorResolver.ResolveColor(PowerPointPackageFixture.ReadNode(complement), default));
        Assert.Equal(OfficeColor.FromRgb(204, 153, 102), OfficeOpenXmlThemeColorResolver.ResolveColor(PowerPointPackageFixture.ReadNode(inverse), default));
    }

    [Fact]
    public void ThemeColorResolver_UsesEveryDrawingColorChoiceAsPlaceholder() {
        var themeFill = new SolidFill(new SchemeColor {
            Val = SchemeColorValues.PhColor
        });
        var references = new DocumentFormat.OpenXml.OpenXmlElement[] {
            new FillReference(new RgbColorModelHex { Val = "FF0000" }),
            new FillReference(new RgbColorModelPercentage {
                RedPortion = 100000,
                GreenPortion = 0,
                BluePortion = 0
            }),
            new FillReference(new HslColor {
                HueValue = 0,
                SatValue = 100000,
                LumValue = 50000
            })
        };

        Assert.All(references, reference => Assert.Equal(
            OfficeColor.FromRgb(255, 0, 0),
            OfficeOpenXmlThemeColorResolver.ResolveColor(
                PowerPointPackageFixture.ReadNode(themeFill), default, PowerPointPackageFixture.ReadNode(reference))));
    }

    [Fact]
    public void ThemeColorResolver_ConvertsLinearScRgbToSrgbChannels() {
        var color = new RgbColorModelPercentage {
            RedPortion = 50000,
            GreenPortion = 25000,
            BluePortion = 0
        };

        Assert.Equal(OfficeColor.FromRgb(188, 137, 0),
            OfficeOpenXmlThemeColorResolver.ResolveColor(PowerPointPackageFixture.ReadNode(color), default));
    }

    [Fact]
    public void ThemeColorResolver_ResolvesHslThemeSchemeEntries() {
        var scheme = new ColorScheme(
            new Accent1Color(new HslColor {
                HueValue = 0,
                SatValue = 100000,
                LumValue = 50000
            })) { Name = "HSL theme" };
        var fill = new SolidFill(new SchemeColor {
            Val = SchemeColorValues.Accent1
        });

        Assert.Equal(OfficeColor.FromRgb(255, 0, 0),
            OfficeOpenXmlThemeColorResolver.ResolveColor(PowerPointPackageFixture.ReadNode(fill), PowerPointPackageFixture.ReadNode(scheme)));
    }
}
