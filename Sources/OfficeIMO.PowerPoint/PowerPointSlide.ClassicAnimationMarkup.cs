using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private static bool HasClassicSound(PowerPointClassicAnimation animation) =>
            animation.PlaysSound && !string.IsNullOrEmpty(animation.SoundRelationshipId);

        private static void AppendClassicDimColor(OfficeXmlNode to, uint rawColor) {
            const int a = OfficeXmlNamespaces.DrawingML;
            string? scheme = (rawColor >> 24) switch {
                0 => "lt1", 1 => "dk1", 2 => "accent4", 3 => "dk2",
                4 => "lt2", 5 => "accent1", 6 => "accent2", 7 => "accent3",
                _ => null
            };
            if (scheme != null) {
                to.Append(to.CreateElement(a, "schemeClr")).SetAttribute("val", scheme);
                return;
            }
            string rgb = string.Concat(
                unchecked((byte)rawColor).ToString("X2", CultureInfo.InvariantCulture),
                unchecked((byte)(rawColor >> 8)).ToString("X2", CultureInfo.InvariantCulture),
                unchecked((byte)(rawColor >> 16)).ToString("X2", CultureInfo.InvariantCulture));
            to.Append(to.CreateElement(a, "srgbClr")).SetAttribute("val", rgb);
        }

        private static void WriteClassicAnimationMetadata(OfficeXmlNode slide, IReadOnlyList<PowerPointClassicAnimation> animations) {
            const int p = ClassicPresentationNamespace;
            OfficeXmlNode list = slide.Child(p, "extLst");
            foreach (OfficeXmlNode item in list.Children(p, "ext")) {
                if (item.Attribute("uri") != ClassicAnimationExtensionUri) continue;
                item.Remove();
                break;
            }
            if (animations.Count == 0) {
                if (!ClassicChildren(list).Any()) list.Remove();
                return;
            }
            if (list.IsNone) list = AppendTimingChild(slide, "extLst");
            OfficeXmlNode extension = AppendTimingChild(list, "ext");
            extension.SetAttribute("uri", ClassicAnimationExtensionUri);
            OfficeXmlNode metadata = extension.Append(extension.CreateElement(ClassicAnimationNamespace, "classicAnimations", "oimo"));
            foreach (PowerPointClassicAnimation animation in animations) {
                OfficeXmlNode element = metadata.Append(metadata.CreateElement(ClassicAnimationNamespace, "animation", "oimo"));
                element.SetUInt32Attribute("shapeId", animation.ShapeId);
                element.SetInt32Attribute("effect", (byte)animation.Effect);
                element.SetInt32Attribute("direction", animation.Direction);
                element.SetInt32Attribute("build", (byte)animation.BuildType);
                element.SetAttribute("automatic", animation.Automatic.ToString());
                element.SetInt32Attribute("delay", animation.DelayMilliseconds);
                element.SetInt32Attribute("order", animation.Order);
                element.SetAttribute("reverse", animation.Reverse.ToString());
                element.SetAttribute("animateBackground", animation.AnimateBackground.ToString());
                element.SetInt32Attribute("after", (byte)animation.AfterEffect);
                element.SetInt32Attribute("textBuild", (byte)animation.TextBuild);
                element.SetUInt32Attribute("dimColor", animation.RawDimColor);
                element.SetAttribute("playsSound", animation.PlaysSound.ToString());
                element.SetAttribute("stopsSound", animation.StopsSound.ToString());
                if (!HasClassicSound(animation)) continue;
                OfficeXmlNode sound = AppendTimingChild(element, "snd");
                sound.SetAttribute(OfficeXmlNamespaces.Relationships, "embed", animation.SoundRelationshipId);
                sound.SetAttribute("name", animation.SoundName ?? "Animation Sound");
            }
        }
    }
}
