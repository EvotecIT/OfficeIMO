using OfficeIMO.Rtf.Syntax;

namespace OfficeIMO.Rtf;

internal static partial class RtfSemanticReader {
    private sealed partial class Binder {
        private void ApplyListOverride(CharacterState state) {
            state.ListDefinitionId = null;
            ApplyListLevel(state);
        }

        private void ApplyListLevel(CharacterState state) {
            RtfListFormatting? formatting = _document.ResolveListFormatting(new RtfParagraph {
                StyleId = state.ParagraphStyleId,
                ListId = state.ListId,
                ListLevel = state.ListLevel,
                ListDefinitionId = state.ListDefinitionId,
                ListKind = state.ListKind
            });
            if (formatting == null) { state.ListKind = RtfListKind.None; return; }
            state.ListDefinitionId = formatting.DefinitionId;
            state.ListKind = formatting.Level.Kind;
            state.LeftIndentTwips ??= formatting.Level.LeftIndentTwips;
            state.FirstLineIndentTwips ??= formatting.Level.FirstLineIndentTwips;
        }

        private static IReadOnlyList<RtfListDefinition> ReadListDefinitions(RtfGroup root, int ansiCodePage, int unicodeSkipCount) {
            RtfGroup? listTable = root.Children.OfType<RtfGroup>().FirstOrDefault(group => group.Destination == "listtable");
            unicodeSkipCount = GetUnicodeSkipCountBefore(root, listTable);
            if (listTable == null) return Array.Empty<RtfListDefinition>();

            var definitions = new List<RtfListDefinition>();
            foreach (RtfGroup listGroup in listTable.Children.OfType<RtfGroup>().Where(group => group.Destination == "list")) {
                RtfListDefinition? definition = ReadListDefinition(listGroup, ansiCodePage, unicodeSkipCount);
                if (definition != null) {
                    definitions.Add(definition);
                }
            }

            return definitions;
        }

        /// <summary>Gives each picture bullet its picture, which the list table stores once for all levels.</summary>
        private void ReadListPictures(RtfGroup root, int ansiCodePage) {
            RtfGroup? group = root.Children.OfType<RtfGroup>().FirstOrDefault(item => item.Destination == "listtable")?
                .Children.OfType<RtfGroup>().FirstOrDefault(item => item.Destination == "listpicture");
            if (group == null) return;
            CharacterState state = CreateInitialState(ansiCodePage, hasExplicitAnsiCodePage: true, unicodeSkipCount: 1);
            var pictures = new List<RtfImage?>();
            Collect(group);
            foreach (RtfListLevel level in _document.EnumerateListLevels()) {
                if (level.PictureIndex is int index && index >= 0 && index < pictures.Count) level.Picture = pictures[index];
            }

            void Collect(RtfGroup parent) {
                foreach (RtfGroup child in parent.Children.OfType<RtfGroup>()) {
                    if (child.Destination == "pict") pictures.Add(ReadPicture(child, state));
                    else if (child.Destination != "nonshppict") Collect(child);
                }
            }
        }

        private static RtfListDefinition? ReadListDefinition(RtfGroup listGroup, int ansiCodePage, int unicodeSkipCount) {
            int? listId = null;
            int? templateId = null;
            string? name = null;
            var levels = new List<RtfListLevel>();

            foreach (RtfNode node in listGroup.Children) {
                if (node is RtfControlWord control) {
                    switch (control.Name) {
                        case "listid":
                            listId = control.Parameter;
                            break;
                        case "listtemplateid":
                            templateId = control.Parameter;
                            break;
                    }
                } else if (node is RtfGroup group) {
                    if (group.Destination == "listlevel") {
                        levels.Add(ReadListLevel(group, levels.Count, ansiCodePage, unicodeSkipCount));
                    } else if (group.Destination == "listname") {
                        name = CleanListText(CollectPlainText(group, ansiCodePage, unicodeSkipCount));
                    }
                }
            }

            if (!listId.HasValue) return null;

            var definition = new RtfListDefinition(listId.Value) {
                TemplateId = templateId,
                Name = name
            };
            foreach (RtfListLevel level in levels) {
                definition.AddParsedLevel(level);
            }

            return definition;
        }

        private static RtfListLevel ReadListLevel(RtfGroup levelGroup, int levelIndex, int ansiCodePage, int unicodeSkipCount) {
            int? numberFormat = null;
            int? numberFormatN = null;
            int? startAt = null;
            OfficeHorizontalAlignment? alignment = null;
            OfficeHorizontalAlignment? alignmentN = null;
            RtfListLevelFollowCharacter? followCharacter = null;
            int? space = null;
            int? indent = null;
            bool? legalNumbering = null;
            bool? noRestart = null;
            int? pictureIndex = null;
            bool pictureNoSize = false;
            int? leftIndent = null;
            int? firstLineIndent = null;
            string? levelText = null;
            string? levelNumbers = null;
            var markerFormat = new RtfRun(string.Empty);

            foreach (RtfNode node in levelGroup.Children) {
                if (node is RtfControlWord control) {
                    switch (control.Name) {
                        case "levelnfc":
                            numberFormat = control.Parameter;
                            break;
                        case "levelnfcn":
                            numberFormatN = control.Parameter;
                            break;
                        case "leveljc":
                            alignment = ToListLevelAlignment(control.Parameter);
                            break;
                        case "leveljcn":
                            alignmentN = ToListLevelAlignment(control.Parameter);
                            break;
                        case "levelfollow":
                            followCharacter = ToListLevelFollowCharacter(control.Parameter);
                            break;
                        case "levelstartat":
                            startAt = control.Parameter;
                            break;
                        case "levelspace":
                            space = control.Parameter;
                            break;
                        case "levelindent":
                            indent = control.Parameter;
                            break;
                        case "levellegal":
                            legalNumbering = !control.HasParameter || control.Parameter != 0;
                            break;
                        case "levelnorestart":
                            noRestart = !control.HasParameter || control.Parameter != 0;
                            break;
                        case "levelpicture":
                            pictureIndex = control.Parameter;
                            break;
                        case "levelpicturenosize":
                            pictureNoSize = !control.HasParameter || control.Parameter != 0;
                            break;
                        case "li":
                            leftIndent = control.Parameter;
                            break;
                        case "fi":
                            firstLineIndent = control.Parameter;
                            break;
                        case "plain":
                            markerFormat = new RtfRun(string.Empty);
                            break;
                        default:
                            ApplyListMarkerFormat(control, markerFormat);
                            break;
                    }
                } else if (node is RtfGroup group) {
                    if (group.Destination == "leveltext") {
                        levelText = RtfListTextCodec.DecodeText(CollectListText(group, ansiCodePage, unicodeSkipCount));
                    } else if (group.Destination == "levelnumbers") {
                        levelNumbers = RtfListTextCodec.DecodeNumbers(CollectListText(group, ansiCodePage, unicodeSkipCount));
                    }
                }
            }

            var level = new RtfListLevel(levelIndex, GetListKind(numberFormatN ?? numberFormat, levelText)) {
                NumberFormat = numberFormat,
                NumberFormatN = numberFormatN,
                Alignment = alignment,
                AlignmentN = alignmentN,
                FollowCharacter = followCharacter,
                StartAt = startAt,
                SpaceTwips = space,
                IndentTwips = indent,
                LegalNumbering = legalNumbering,
                NoRestart = noRestart,
                PictureIndex = pictureIndex,
                PictureNoSize = pictureNoSize,
                Text = levelText,
                Numbers = levelNumbers,
                LeftIndentTwips = leftIndent,
                FirstLineIndentTwips = firstLineIndent,
                MarkerFormat = markerFormat
            };
            return level;
        }

        private static void ApplyListMarkerFormat(RtfControlWord control, RtfRun format) {
            bool on = !control.HasParameter || control.Parameter != 0;
            switch (control.Name) {
                case "f": format.FontId = control.Parameter; break;
                case "fs": if (control.Parameter is > 0) format.FontSizePoints = control.Parameter.Value / 2d; break;
                case "cf": format.ForegroundColorIndex = control.Parameter; break;
                case "highlight": format.HighlightColorIndex = control.Parameter; break;
                case "b": format.DirectBold = on; break;
                case "i": format.DirectItalic = on; break;
                case "strike": format.Strikethrough = on; break;
                case "caps": format.CapsStyle = on ? RtfCapsStyle.Caps : RtfCapsStyle.None; break;
                case "scaps": format.CapsStyle = on ? RtfCapsStyle.SmallCaps : RtfCapsStyle.None; break;
                case "ulnone": format.DirectUnderlineStyle = OfficeTextDecorationStyle.None; break;
                default:
                    if (IsUnderlineControl(control.Name)) format.DirectUnderlineStyle = ReadStyleUnderline(control);
                    break;
            }
        }

        private static bool IsUnderlineControl(string name) => name is "ul" or "ulw" or "uldb" or "uld" or "uldash" or "uldashd" or "uldashdd" or
            "ulth" or "ulthd" or "ulthdash" or "ulthdashd" or "ulthdashdd" or "ulwave" or "ulhwave" or "uldbwave" or "ulldash" or "ulthldash";

        private static OfficeHorizontalAlignment? ToListLevelAlignment(int? value) {
            switch (value) {
                case 0:
                    return OfficeHorizontalAlignment.Left;
                case 1:
                    return OfficeHorizontalAlignment.Center;
                case 2:
                    return OfficeHorizontalAlignment.Right;
                default:
                    return null;
            }
        }

        private static RtfListLevelFollowCharacter? ToListLevelFollowCharacter(int? value) {
            switch (value) {
                case 0:
                    return RtfListLevelFollowCharacter.Tab;
                case 1:
                    return RtfListLevelFollowCharacter.Space;
                case 2:
                    return RtfListLevelFollowCharacter.Nothing;
                default:
                    return null;
            }
        }

        private static IReadOnlyList<RtfListOverride> ReadListOverrides(RtfGroup root, int ansiCodePage, int unicodeSkipCount) {
            RtfGroup? overrideTable = root.Children.OfType<RtfGroup>().FirstOrDefault(group => group.Destination == "listoverridetable");
            unicodeSkipCount = GetUnicodeSkipCountBefore(root, overrideTable);
            if (overrideTable == null) return Array.Empty<RtfListOverride>();

            var overrides = new List<RtfListOverride>();
            foreach (RtfGroup overrideGroup in overrideTable.Children.OfType<RtfGroup>().Where(group => group.Destination == "listoverride")) {
                int? listId = null;
                int? overrideId = null;
                int? overrideCount = null;
                var levelOverrides = new List<RtfListLevelOverride>();
                foreach (RtfNode node in overrideGroup.Children) {
                    if (node is RtfControlWord control) {
                        switch (control.Name) {
                            case "listid":
                                listId = control.Parameter;
                                break;
                            case "ls":
                                overrideId = control.Parameter;
                                break;
                            case "listoverridecount":
                                overrideCount = control.Parameter;
                                break;
                        }
                    } else if (node is RtfGroup group && group.Destination == "lfolevel") {
                        RtfListLevelOverride? levelOverride = ReadListLevelOverride(group, levelOverrides.Count, ansiCodePage, unicodeSkipCount);
                        if (levelOverride != null) {
                            levelOverrides.Add(levelOverride);
                        }
                    }
                }

                if (overrideId.HasValue && listId.HasValue) {
                    var listOverride = new RtfListOverride(overrideId.Value, listId.Value) {
                        OverrideCount = overrideCount
                    };
                    foreach (RtfListLevelOverride levelOverride in levelOverrides) {
                        levelOverride.LevelIndex = listOverride.LevelOverrides.Count;
                        listOverride.AddParsedLevelOverride(levelOverride);
                    }

                    overrides.Add(listOverride);
                }
            }

            return overrides;
        }

        private static RtfListLevelOverride ReadListLevelOverride(RtfGroup group, int levelIndex, int ansiCodePage, int unicodeSkipCount) {
            var levelOverride = new RtfListLevelOverride();
            foreach (RtfNode node in group.Children) {
                if (node is RtfGroup levelGroup && levelGroup.Destination == "listlevel") {
                    levelOverride.Formatting = ReadListLevel(levelGroup, levelIndex, ansiCodePage, unicodeSkipCount);
                    continue;
                }
                if (!(node is RtfControlWord control)) {
                    continue;
                }

                switch (control.Name) {
                    case "listoverrideformat":
                        levelOverride.OverrideFormat = !control.HasParameter || control.Parameter != 0;
                        break;
                    case "listoverridestartat":
                        levelOverride.OverrideStartAt = !control.HasParameter || control.Parameter != 0;
                        break;
                    case "levelstartat":
                        levelOverride.StartAt = control.Parameter;
                        break;
                }
            }

            return levelOverride;
        }

        private static RtfListKind GetListKind(int? numberFormat, string? levelText) {
            if (numberFormat == 23 || (levelText != null && levelText.IndexOf('\u2022') >= 0)) {
                return RtfListKind.Bullet;
            }

            return RtfListKind.Decimal;
        }

        private static string CleanListText(string text) {
            string cleaned = text.Trim().TrimEnd(';').Trim();
            while (cleaned.Length > 0 && char.IsControl(cleaned[0])) {
                cleaned = cleaned.Substring(1);
            }

            return cleaned.Trim();
        }
    }
}
