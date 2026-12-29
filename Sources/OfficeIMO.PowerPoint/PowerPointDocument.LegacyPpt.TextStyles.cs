using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private static void ApplyLegacyMasterTextStyles(
            PowerPointPartRef ownerPart, OfficeXmlNode slideMaster,
            IReadOnlyList<LegacyPptTextMasterStyle> source, LegacyPptTextMasterStyle? defaultTextStyle) {
            if (source.Count == 0) return;
            LegacyPptTextMasterStyle? title = FindUsableStyle(source,
                LegacyPptTextType.Title, LegacyPptTextType.CenterTitle);
            LegacyPptTextMasterStyle? body = FindUsableStyle(source,
                LegacyPptTextType.Body, LegacyPptTextType.CenterBody,
                LegacyPptTextType.HalfBody, LegacyPptTextType.QuarterBody);
            LegacyPptTextMasterStyle? other = FindUsableStyle(source, LegacyPptTextType.Other) ?? defaultTextStyle
                ?? FindUsableStyle(source, LegacyPptTextType.Notes);

            OfficeXmlNode styles = slideMaster.SetChild(LegacyPptXml.P, "txStyles", PSlideMasterView.Order);
            AppendLegacyTextStyleLevels(ownerPart, styles.AddP("titleStyle"), title);
            AppendLegacyTextStyleLevels(ownerPart, styles.AddP("bodyStyle"), body);
            AppendLegacyTextStyleLevels(ownerPart, styles.AddP("otherStyle"), other);
        }

        private static LegacyPptTextMasterStyle? FindUsableStyle(
            IReadOnlyList<LegacyPptTextMasterStyle> styles,
            params LegacyPptTextType[] preferredTypes) {
            foreach (LegacyPptTextType type in preferredTypes) {
                LegacyPptTextMasterStyle? style = styles.FirstOrDefault(candidate =>
                    candidate.TextType == type && !candidate.IsTruncated && candidate.Levels.Count != 0);
                if (style != null) return style;
            }
            return null;
        }

        private static void AppendLegacyTextStyleLevels(PowerPointPartRef ownerPart,
            OfficeXmlNode target,
            LegacyPptTextMasterStyle? source) {
            if (source == null) return;
            foreach (LegacyPptTextMasterStyleLevel level in LegacyPptTextStyleCascade.ResolveLevels(source)) {
                AppendLegacyTextStyleLevel(ownerPart, target, level);
            }
        }

        private static void AppendLegacyTextStyleLevel(PowerPointPartRef ownerPart, OfficeXmlNode target,
            LegacyPptTextMasterStyleLevel level) {
            OfficeXmlNode properties = target.AddA(GetLevelParagraphPropertiesName(level.Level));
            LegacyPptTextProjection.ApplyParagraphFormatting(properties,
                level.ParagraphProperties, includeLevel: false,
                pictureBullet => ProjectLegacyPictureBullet(ownerPart, pictureBullet));
            LegacyPptTextProjection.AppendDefaultRunProperties(properties, level.CharacterProperties);
        }

        /// <summary>
        /// Gives the placeholders of a layout the binary styles for centered, half-size and quarter-size text. A slide
        /// master has one title and one body style, so these belong to the layout.
        /// </summary>
        private static void ApplyLegacyLayoutTextStyles(PowerPointPartRef layoutPart, IReadOnlyList<LegacyPptShape> shapes,
            LegacyPptMaster? master) {
            if (master == null) return;
            foreach (OfficeXmlNode shape in layoutPart.Root.Child(LegacyP, "cSld").Child(LegacyP, "spTree")
                         .Children(LegacyP, "sp").ToList()) {
                OfficeXmlNode listStyle = shape.Child(LegacyP, "txBody").Child(LegacyPptXml.A, "lstStyle");
                int? index = shape.Path(LegacyP, "nvSpPr", "nvPr", "ph").Int("idx");
                if (listStyle.IsNone || listStyle.FirstChild.Exists || !index.HasValue) continue;
                if (shapes.FirstOrDefault(source => source.Placeholder?.Position == index)?.TextBody.TextType
                        is not LegacyPptTextType type
                    || LegacyPptTextStyleCascade.BaseTypeOf(type) == type
                    || LegacyPptTextStyleCascade.FindUsable(master.TextMasterStyles, type) == null) continue;
                foreach (LegacyPptTextMasterStyleLevel level in LegacyPptTextStyleCascade.Resolve(master.TextMasterStyles, type)) {
                    AppendLegacyTextStyleLevel(layoutPart, listStyle, level);
                }
            }
        }

        private static string GetLevelParagraphPropertiesName(ushort level) =>
            level switch {
                0 => "lvl1pPr",
                1 => "lvl2pPr",
                2 => "lvl3pPr",
                3 => "lvl4pPr",
                4 => "lvl5pPr",
                _ => throw new ArgumentOutOfRangeException(nameof(level))
            };
    }
}
