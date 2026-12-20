using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

public abstract partial class PowerPointShape {
    /// <summary>Local outer shadow. Opacity includes the original color's alpha, from zero to one.</summary>
    public (OfficeColor? Color, OfficeLength Blur, OfficeLength Distance, double AngleDegrees, double Opacity, bool RotateWithShape)? ShadowEffect {
        get {
            OfficeXmlNode effect = GetEffect("outerShdw");
            if (effect.IsNone) return null;
            var paint = PowerPointDrawingColor.ReadEffect(effect);
            return (paint.Color, EffectLength(effect, "blurRad"), EffectLength(effect, "dist"),
                (effect.Int32Attribute("dir") ?? 0) / 60000D, paint.Opacity, effect.BooleanAttribute("rotWithShape") ?? true);
        }
    }

    /// <summary>Local glow. Opacity includes the original color's alpha, from zero to one.</summary>
    public (OfficeColor? Color, OfficeLength Radius, double Opacity)? GlowEffect {
        get {
            OfficeXmlNode effect = GetEffect("glow");
            if (effect.IsNone) return null;
            var paint = PowerPointDrawingColor.ReadEffect(effect);
            return (paint.Color, EffectLength(effect, "rad"), paint.Opacity);
        }
    }

    /// <summary>Soft edge radius, or null when the shape has no local soft edge.</summary>
    public OfficeLength? SoftEdgeRadius {
        get {
            OfficeXmlNode effect = GetEffect("softEdge");
            return effect.IsNone ? null : EffectLength(effect, "rad");
        }
    }

    /// <summary>Local blur radius and whether the blur can extend outside the shape.</summary>
    public (OfficeLength Radius, bool Grow)? BlurEffect {
        get {
            OfficeXmlNode effect = GetEffect("blur");
            return effect.IsNone ? null : (EffectLength(effect, "rad"), effect.BooleanAttribute("grow") ?? true);
        }
    }

    /// <summary>Local reflection geometry and fade. Opacities and positions are percentages from zero to 100.</summary>
    public (OfficeLength Blur, OfficeLength Distance, double DirectionDegrees, double FadeDirectionDegrees,
        double StartOpacityPercent, double EndOpacityPercent, double StartPositionPercent, double EndPositionPercent,
        PowerPointRectangleAlignment Alignment, bool RotateWithShape)? ReflectionEffect {
        get {
            OfficeXmlNode effect = GetEffect("reflection");
            if (effect.IsNone) return null;
            if (!PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(effect.Attribute("algn") ?? "b", out PowerPointRectangleAlignment alignment))
                return null;
            return (EffectLength(effect, "blurRad"), EffectLength(effect, "dist"),
                (effect.Int32Attribute("dir") ?? 0) / 60000D, (effect.Int32Attribute("fadeDir") ?? 5400000) / 60000D,
                Percent("stA", 100000), Percent("endA", 0), Percent("stPos", 0), Percent("endPos", 100000),
                alignment, effect.BooleanAttribute("rotWithShape") ?? true);

            double Percent(string name, int fallback) =>
                (OfficeDrawingColorTransforms.ParsePercentage(effect.Attribute(name)) ?? fallback) / 1000D;
        }
    }

    private static OfficeLength EffectLength(OfficeXmlNode effect, string name) =>
        OfficeLength.Emus(effect.Int64Attribute(name) ?? 0L);
}
