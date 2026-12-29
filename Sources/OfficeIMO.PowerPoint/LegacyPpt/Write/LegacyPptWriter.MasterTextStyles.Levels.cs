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
        /// Copies a master text style and states every value that a level leaves out but a level above it sets. In
        /// DrawingML such a value comes from the defaults, while a binary level takes it from the level above.
        /// </summary>
        private static OfficeXmlNode CompleteMasterTextStyle(LegacyPptWriterTextStyleSource source, OfficeXmlNode style,
            ref LegacyPptWriterPictureBulletCatalog pictureBullets) {
            if (style.IsNone) return style;
            OfficeXmlNode copy = Copy(style);
            pictureBullets = pictureBullets.WithCopy(style, copy);
            OfficeXmlNode defaults = source.Presentation == null ? default
                : source.Presentation.PresentationPartRef.Root.Child(Pml, "defaultTextStyle");
            var paragraphNames = new HashSet<string>(StringComparer.Ordinal);
            var runNames = new HashSet<string>(StringComparer.Ordinal);
            // Levels after the last one of the style are not written and take nothing from it.
            int last = copy.Children().ToList().Select(GetMasterTextStyleLevel).DefaultIfEmpty(-1).Max();
            for (int index = 0; index <= last; index++) {
                string name = "lvl" + (char)('1' + index) + "pPr";
                OfficeXmlNode level = copy.Child(A, name);
                OfficeXmlNode run = level.Child(A, "defRPr");
                bool completesParagraph = paragraphNames.Count != 0, completesRun = runNames.Count != 0;
                if ((completesParagraph || completesRun) && level.IsNone) level = copy.AppendNew(A, name);
                if (completesRun && run.IsNone) run = level.AppendNew(A, "defRPr");
                // The same order in which the text of a slide finds its values.
                OfficeXmlNode[] sources = { copy.Child(A, "defPPr"), defaults.Child(A, name), defaults.Child(A, "defPPr") };
                if (completesParagraph) {
                    CompleteLevel(level, sources, paragraphNames, DefaultParagraphAttributes, ParagraphChoices);
                }
                if (completesRun) {
                    CompleteLevel(run, sources.Select(item => item.Child(A, "defRPr")).ToArray(), runNames,
                        DefaultRunAttributes, RunChoices);
                }
                CollectStated(level, paragraphNames, DefaultParagraphAttributes, ParagraphChoices);
                // The first line of a level is stored as margin plus indent, so the two belong together.
                if (paragraphNames.Contains("marL") || paragraphNames.Contains("indent")) {
                    paragraphNames.Add("marL");
                    paragraphNames.Add("indent");
                }
                CollectStated(run, runNames, DefaultRunAttributes, RunChoices);
            }
            return copy;
        }

        private static void CollectStated(OfficeXmlNode properties, HashSet<string> names,
            Dictionary<string, string> attributes, string[][] choices) {
            if (properties.IsNone) return;
            names.UnionWith(attributes.Keys.Where(name => properties.Attribute(name) != null));
            names.UnionWith(choices.Where(choice => choice.Any(name => properties.Child(A, name).Exists))
                .Select(choice => choice[0]));
        }

        private static void CompleteLevel(OfficeXmlNode properties, OfficeXmlNode[] sources, HashSet<string> names,
            Dictionary<string, string> attributes, string[][] choices) {
            foreach (KeyValuePair<string, string> attribute in attributes) {
                if (!names.Contains(attribute.Key) || properties.Attribute(attribute.Key) != null) continue;
                string? value = sources.Select(source => source.Attribute(attribute.Key)).FirstOrDefault(item => item != null);
                properties.SetAttribute(attribute.Key, value ?? attribute.Value);
            }
            foreach (string[] choice in choices) {
                if (!names.Contains(choice[0]) || choice.Any(name => properties.Child(A, name).Exists)) continue;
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
