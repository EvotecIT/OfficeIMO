using System.Globalization;

namespace OfficeIMO.Html;

internal static partial class RtfHtmlReader {
    private sealed partial class ReadContext {
        private void ApplyListTables(Dictionary<string, string> values) {
            var definitions = new List<RtfListDefinition>();
            for (int index = 0; ; index++) {
                string prefix = "definition." + index.ToString(CultureInfo.InvariantCulture);
                int? id = ReadInt(values, prefix + ".id");
                if (!id.HasValue) {
                    break;
                }

                var definition = new RtfListDefinition(id.Value) {
                    TemplateId = ReadInt(values, prefix + ".templateId"),
                    Name = ReadString(values, prefix + ".name")
                };

                int levelCount = ReadInt(values, prefix + ".level.count") ?? 0;
                for (int levelIndex = 0; levelIndex < levelCount; levelIndex++) {
                    AddListLevel(definition, values, prefix + ".level." + levelIndex.ToString(CultureInfo.InvariantCulture));
                }

                definitions.Add(definition);
            }

            var overrides = new List<RtfListOverride>();
            for (int index = 0; ; index++) {
                string prefix = "override." + index.ToString(CultureInfo.InvariantCulture);
                int? id = ReadInt(values, prefix + ".id");
                int? listId = ReadInt(values, prefix + ".listId");
                if (!id.HasValue || !listId.HasValue) {
                    break;
                }

                var listOverride = new RtfListOverride(id.Value, listId.Value) {
                    OverrideCount = ReadInt(values, prefix + ".overrideCount")
                };

                int levelOverrideCount = ReadInt(values, prefix + ".levelOverride.count") ?? 0;
                for (int levelOverrideIndex = 0; levelOverrideIndex < levelOverrideCount; levelOverrideIndex++) {
                    AddListLevelOverride(listOverride, values, prefix + ".levelOverride." + levelOverrideIndex.ToString(CultureInfo.InvariantCulture));
                }

                overrides.Add(listOverride);
            }

            // Many levels can name one picture, so its data is decoded once.
            var pictureData = new Dictionary<int, byte[]>();
            foreach (RtfListLevel level in definitions.SelectMany(item => item.Levels)
                .Concat(overrides.SelectMany(item => item.LevelOverrides).Select(item => item.Formatting).OfType<RtfListLevel>())) {
                if (level.PictureIndex is not int pictureIndex) continue;
                string prefix = "picture." + pictureIndex.ToString(CultureInfo.InvariantCulture);
                if (!pictureData.TryGetValue(pictureIndex, out byte[]? data)) pictureData.Add(pictureIndex, data = DecodeBytes(ReadString(values, prefix + ".data")));
                if (data.Length == 0) continue;
                level.Picture = new RtfImage(ParseImageFormat(ReadString(values, prefix + ".format")), data) {
                    DesiredWidthTwips = ReadInt(values, prefix + ".width"),
                    DesiredHeightTwips = ReadInt(values, prefix + ".height"),
                    SourceWidth = ReadInt(values, prefix + ".sourceWidth"),
                    SourceHeight = ReadInt(values, prefix + ".sourceHeight"),
                    ScaleXPercent = ReadInt(values, prefix + ".scaleX"),
                    ScaleYPercent = ReadInt(values, prefix + ".scaleY"),
                    CropLeftTwips = ReadInt(values, prefix + ".cropLeft"),
                    CropTopTwips = ReadInt(values, prefix + ".cropTop"),
                    CropRightTwips = ReadInt(values, prefix + ".cropRight"),
                    CropBottomTwips = ReadInt(values, prefix + ".cropBottom"),
                    AltText = ReadString(values, prefix + ".altText")
                };
            }

            if (definitions.Count > 0) {
                _document.ReplaceListDefinitions(definitions);
            }

            if (overrides.Count > 0) {
                _document.ReplaceListOverrides(overrides);
            }
        }

        private static void AddListLevel(RtfListDefinition definition, Dictionary<string, string> values, string prefix) {
            definition.AddParsedLevel(ReadListLevel(values, prefix, definition.Levels.Count));
        }

        private static RtfListLevel ReadListLevel(Dictionary<string, string> values, string prefix, int index) {
            var level = new RtfListLevel(index, ReadEnum(values, prefix + ".kind", RtfListKind.Decimal));
            level.NumberFormat = ReadInt(values, prefix + ".numberFormat");
            level.NumberFormatN = ReadInt(values, prefix + ".numberFormatN");
            level.Alignment = ReadEnum<OfficeHorizontalAlignment>(values, prefix + ".alignment");
            level.AlignmentN = ReadEnum<OfficeHorizontalAlignment>(values, prefix + ".alignmentN");
            level.FollowCharacter = ReadEnum<RtfListLevelFollowCharacter>(values, prefix + ".followCharacter");
            level.StartAt = ReadInt(values, prefix + ".startAt");
            level.SpaceTwips = ReadInt(values, prefix + ".spaceTwips");
            level.IndentTwips = ReadInt(values, prefix + ".indentTwips");
            level.LegalNumbering = ReadBool(values, prefix + ".legalNumbering");
            level.NoRestart = ReadBool(values, prefix + ".noRestart");
            level.PictureIndex = ReadInt(values, prefix + ".pictureIndex");
            level.PictureNoSize = ReadBool(values, prefix + ".pictureNoSize") == true;
            level.Text = ReadString(values, prefix + ".text");
            level.Numbers = ReadString(values, prefix + ".numbers");
            level.LeftIndentTwips = ReadInt(values, prefix + ".leftIndentTwips");
            level.FirstLineIndentTwips = ReadInt(values, prefix + ".firstLineIndentTwips");
            RtfRun marker = level.MarkerFormat;
            marker.FontId = ReadInt(values, prefix + ".marker.font");
            marker.FontSizePoints = ReadDouble(values, prefix + ".marker.size");
            marker.ForegroundColorIndex = ReadInt(values, prefix + ".marker.color");
            marker.HighlightColorIndex = ReadInt(values, prefix + ".marker.highlight");
            marker.DirectBold = ReadBool(values, prefix + ".marker.bold");
            marker.DirectItalic = ReadBool(values, prefix + ".marker.italic");
            marker.DirectUnderlineStyle = ReadEnum<OfficeTextDecorationStyle>(values, prefix + ".marker.underline");
            marker.Strikethrough = ReadBool(values, prefix + ".marker.strike") == true;
            marker.CapsStyle = ReadEnum(values, prefix + ".marker.caps", RtfCapsStyle.None);
            return level;
        }

        private static void AddListLevelOverride(RtfListOverride listOverride, Dictionary<string, string> values, string prefix) {
            RtfListLevelOverride levelOverride = listOverride.AddLevelOverride();
            levelOverride.LevelIndex = ReadInt(values, prefix + ".levelIndex") ?? levelOverride.LevelIndex;
            levelOverride.OverrideFormat = ReadBool(values, prefix + ".overrideFormat");
            levelOverride.OverrideStartAt = ReadBool(values, prefix + ".overrideStartAt");
            levelOverride.StartAt = ReadInt(values, prefix + ".startAt");
            if (values.ContainsKey(prefix + ".formatting.kind")) levelOverride.Formatting = ReadListLevel(values, prefix + ".formatting", levelOverride.LevelIndex ?? 0);
        }
    }
}
