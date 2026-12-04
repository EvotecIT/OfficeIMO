using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordParagraph {
    internal WordCapsStyle ResolveEffectiveCapsStyle() => ResolveEffectiveCapsStyle(GetDirectCapsOverrides());

    internal WordCapsStyle ResolveEffectiveCapsStyle((bool? Caps, bool? SmallCaps) direct) {
        (bool? caps, bool? smallCaps) = direct;
        if (!caps.HasValue || !smallCaps.HasValue) {
            foreach (OfficeXmlNode properties in WordRunFormatting.EnumerateRunStyleProperties(this)) {
                caps ??= properties.WChild("caps").OnOff();
                smallCaps ??= properties.WChild("smallCaps").OnOff();
                if (caps.HasValue && smallCaps.HasValue) break;
            }
            if (!caps.HasValue || !smallCaps.HasValue) {
                OfficeXmlNode defaults = WordRunFormatting.GetDocumentDefaultRunProperties(this);
                caps ??= defaults.WChild("caps").OnOff();
                smallCaps ??= defaults.WChild("smallCaps").OnOff();
            }
        }
        return caps == true ? WordCapsStyle.Caps : smallCaps == true ? WordCapsStyle.SmallCaps : WordCapsStyle.None;
    }

    /// <summary>Reads direct caps toggles without applying inheritance; absent toggles remain null.</summary>
    internal (bool? Caps, bool? SmallCaps) GetDirectCapsOverrides() {
        OfficeXmlNode direct = WordRunFormatting.GetDirectRunProperties(this);
        return (direct.WChild("caps").OnOff(), direct.WChild("smallCaps").OnOff());
    }
}
