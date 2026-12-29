using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.PowerPoint.LegacyPpt.Internal.LegacyPptXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptWriter {
        // What text has when neither its style nor the presentation sets a value.
        private static readonly Dictionary<string, string> DefaultParagraphAttributes = new(StringComparer.Ordinal) {
            ["marL"] = "0", ["indent"] = "0", ["algn"] = "l", ["defTabSz"] = "914400", ["fontAlgn"] = "base", ["rtl"] = "0",
            ["eaLnBrk"] = "1", ["latinLnBrk"] = "0", ["hangingPunct"] = "1"
        };

        private static readonly Dictionary<string, string> DefaultRunAttributes = new(StringComparer.Ordinal) {
            ["b"] = "0", ["i"] = "0", ["u"] = "none", ["kumimoji"] = "0", ["sz"] = "1800", ["baseline"] = "0"
        };

        // Each entry lists the elements that replace each other. The first one stands for the default.
        private static readonly string[][] ParagraphChoices = {
            new[] { "lnSpc" }, new[] { "spcBef" }, new[] { "spcAft" }, new[] { "buClrTx", "buClr" },
            new[] { "buSzTx", "buSzPct", "buSzPts" }, new[] { "buFontTx", "buFont" },
            new[] { "buNone", "buChar", "buAutoNum", "buBlip" }, new[] { "tabLst" }
        };

        private static readonly string[][] RunChoices = {
            new[] { "solidFill", "noFill", "gradFill", "blipFill", "pattFill", "grpFill" }, new[] { "latin" }, new[] { "ea" },
            new[] { "sym" }
        };

        /// <summary>
        /// Copies a master text style and states every value its levels leave out. In DrawingML such a value comes from the
        /// defaults, while a binary level takes it from the level above or from the document.
        /// </summary>
        private static OfficeXmlNode CompleteMasterTextStyle(LegacyPptWriterTextStyleSource source, OfficeXmlNode style,
            ref LegacyPptWriterPictureBulletCatalog pictureBullets) {
            if (style.IsNone) return style;
            OfficeXmlNode copy = Copy(style);
            pictureBullets = pictureBullets.WithCopy(style, copy);
            OfficeXmlNode defaults = source.Presentation == null ? default
                : PowerPointEffectiveRunStyleResolver.PresentationTextDefaults(source.Presentation.PresentationPartRef);
            // Levels after the last one of the style are not written and take nothing from it.
            int last = copy.Children().ToList().Select(GetMasterTextStyleLevel).DefaultIfEmpty(0).Max();
            for (int index = 0; index <= last; index++) {
                string name = "lvl" + (char)('1' + index) + "pPr";
                OfficeXmlNode level = copy.Child(A, name);
                OfficeXmlNode run = level.Child(A, "defRPr");
                if (level.IsNone) level = copy.AppendNew(A, name);
                if (run.IsNone) run = level.AppendNew(A, "defRPr");
                // The same order in which the text of a slide finds its values.
                OfficeXmlNode[] sources = PowerPointEffectiveRunStyleResolver.FindInheritedParagraphProperties(copy, defaults, index).ToArray();
                CompleteLevel(level, sources, DefaultParagraphAttributes, ParagraphChoices);
                CompleteLevel(run, sources.Select(item => item.Child(A, "defRPr")).ToArray(), DefaultRunAttributes, RunChoices);
            }
            return copy;
        }

        private static void CompleteLevel(OfficeXmlNode properties, OfficeXmlNode[] sources,
            Dictionary<string, string> attributes, string[][] choices) {
            foreach (KeyValuePair<string, string> attribute in attributes) {
                if (properties.Attribute(attribute.Key) != null) continue;
                string? value = sources.Select(source => source.Attribute(attribute.Key)).FirstOrDefault(item => item != null);
                properties.SetAttribute(attribute.Key, value ?? attribute.Value);
            }
            foreach (string[] choice in choices) {
                if (choice.Any(name => properties.Child(A, name).Exists)) continue;
                OfficeXmlNode value = sources.SelectMany(source => choice.Select(name => source.Child(A, name)))
                    .FirstOrDefault(child => child.Exists);
                if (value.Exists && value.LocalName is not "buBlip") properties.Append(Copy(value));
                else AppendDefaultChild(properties, choice[0]);
            }
        }

        private static void AppendDefaultChild(OfficeXmlNode properties, string name) {
            // Symbols use the font of the other letters unless a style names one.
            string? typeface = name switch {
                "latin" => "+mn-lt",
                "ea" => "+mn-ea",
                "sym" => properties.Child(A, "latin").Attribute("typeface") ?? "+mn-lt",
                _ => null
            };
            OfficeXmlNode child = properties.AppendNew(A, name);
            if (typeface != null) child.SetAttribute("typeface", typeface);
            else if (name == "solidFill") child.AppendNew(A, "schemeClr").SetAttribute("val", "tx1");
            else if (name is "lnSpc" or "spcBef" or "spcAft") {
                child.AppendNew(A, "spcPct").SetAttribute("val", name == "lnSpc" ? "100000" : "0");
            }
        }
    }
}
