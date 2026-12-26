using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using static OfficeIMO.PowerPoint.LegacyPpt.Internal.LegacyPptXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptWriter {
        /// <summary>
        /// Whether a run attribute the binary character style has no field for only states what text without that field
        /// already shows. PowerPoint writes these on ordinary text, such as <c>strike="noStrike"</c>.
        /// </summary>
        private static bool IsNeutralCharacterAttribute(string name, string? value) => name switch {
            "strike" => value == "noStrike",
            "cap" => value == "none",
            "spc" => value == "0",
            "normalizeH" => value is "0" or "false",
            // Kerning from 12 points up is what PowerPoint gives the text of a binary presentation.
            "kern" => value == "1200",
            _ => false
        };

        /// <summary>Whether a paragraph attribute the binary format has no field for states its default.</summary>
        private static bool IsNeutralParagraphAttribute(string name, string? value) => name == "marR" && value == "0";

        /// <summary>Whether a run child the binary character style has no field for changes nothing about the text.</summary>
        private static bool IsNeutralCharacterChild(OfficeXmlNode child, LegacyPptWriterFontCatalog fonts) {
            if (child.NamespaceId != A) return false;
            return child.LocalName switch {
                // The theme's own complex-script font, which text without one follows.
                "cs" => fonts.HasOneComplexScriptThemeFont && child.Attribute("typeface") is ("+mn-cs" or "+mj-cs"),
                "ln" => child.Children().Count == 1 && !child.Child(A, "noFill").IsNone,
                "effectLst" => !HasChildElements(child),
                "uLnTx" or "uFillTx" => true,
                _ => false
            };
        }

        /// <summary>Whether every theme gives headings and body text the same complex-script font, or none.</summary>
        private static bool HasOneComplexScriptThemeFont(LegacyPptPackageView view) {
            foreach (LegacyPptPartView master in SlideMasterPartsInRelationshipOrder(view)) {
                OfficeXmlNode fonts = master.Theme.Root.Child(A, "themeElements").Child(A, "fontScheme");
                if ((fonts.Child(A, "majorFont").Child(A, "cs").Attribute("typeface") ?? string.Empty)
                    != (fonts.Child(A, "minorFont").Child(A, "cs").Attribute("typeface") ?? string.Empty)) return false;
            }
            return true;
        }

        /// <summary>Whether a text-body attribute the text frame has no field for states its default.</summary>
        private static bool IsNeutralTextBodyAttribute(string name, string? value) => name switch {
            "rot" or "spcCol" => value == "0",
            "rtlCol" or "spcFirstLastPara" or "fromWordArt" or "forceAA" or "upright" or "compatLnSpc" => value is "0" or "false",
            "numCol" => value == "1",
            "vertOverflow" or "horzOverflow" => value == "overflow",
            _ => false
        };

        /// <summary>Whether a text body child only says that the text has no warp.</summary>
        private static bool IsNeutralTextBodyChild(OfficeXmlNode child) =>
            child.Is(A, "prstTxWarp") && child.Attribute("prst") == "textNoShape";

        /// <summary>
        /// Whether a master text style child is outside the five levels binary text has, so no text can use it. The list
        /// default counts when it only names the proofing language, which every run states itself.
        /// </summary>
        private static bool IsUnusedMasterTextStyleChild(OfficeXmlNode child) {
            if (child.NamespaceId != A) return false;
            if (child.LocalName is "lvl6pPr" or "lvl7pPr" or "lvl8pPr" or "lvl9pPr") return true;
            if (child.LocalName != "defPPr" || HasAnyAttribute(child)) return false;
            foreach (OfficeXmlNode properties in child.Children()) {
                if (!properties.Is(A, "defRPr") || HasChildElements(properties)
                    || !HasOnlyAttributes(properties, CharacterMetadataAttributes)) return false;
            }
            return true;
        }

        /// <summary>
        /// Adds the font of <c>a:latin</c>, <c>a:ea</c>, <c>a:sym</c> or <c>a:buFont</c> to the font collection. The
        /// collection has fields for its character set and pitch; <c>panose</c> only helps to pick a substitute.
        /// </summary>
        private static bool TryReadFont(OfficeXmlNode font, LegacyPptWriterFontCatalog fonts, out ushort index,
            out string? reason) {
            if (!HasOnlyAttributes(font, "typeface", "panose", "pitchFamily", "charset") || HasChildElements(font)) {
                index = 0;
                reason = "A typeface contains metadata that has no base binary equivalent.";
                return false;
            }
            return fonts.TryGetOrAdd(font.Attribute("typeface"), out index, out reason,
                font.Int("charset"), font.Int("pitchFamily"));
        }
    }
}
