namespace OfficeIMO.PowerPoint.LegacyPpt.Model {
    /// <summary>
    /// Fills in what a binary master text style leaves out. A level of the title, body, notes and other styles lists only
    /// what differs from the level above it. Centered, half-size and quarter-size styles list only what differs from the
    /// same level of the title or body style.
    /// </summary>
    internal static class LegacyPptTextStyleCascade {
        /// <summary>Gets the complete levels of a text type, or no levels when the master has no usable style for it.</summary>
        internal static IReadOnlyList<LegacyPptTextMasterStyleLevel> Resolve(
            IReadOnlyList<LegacyPptTextMasterStyle> styles, LegacyPptTextType textType) {
            LegacyPptTextMasterStyle? own = FindUsable(styles, textType);
            LegacyPptTextType baseType = BaseTypeOf(textType);
            if (baseType == textType) return own == null ? Array.Empty<LegacyPptTextMasterStyleLevel>() : ResolveLevels(own);

            IReadOnlyList<LegacyPptTextMasterStyleLevel> baseLevels = Resolve(styles, baseType);
            if (own == null) return baseLevels;
            var result = baseLevels.ToDictionary(level => level.Level);
            foreach (LegacyPptTextMasterStyleLevel level in own.Levels) {
                result[level.Level] = result.TryGetValue(level.Level, out LegacyPptTextMasterStyleLevel? parent)
                    ? level.InheritFrom(parent)
                    : level;
            }
            return result.Values.OrderBy(level => level.Level).ToArray();
        }

        internal static IReadOnlyList<LegacyPptTextMasterStyleLevel> ResolveLevels(LegacyPptTextMasterStyle style) {
            var result = new List<LegacyPptTextMasterStyleLevel>(style.Levels.Count);
            foreach (LegacyPptTextMasterStyleLevel level in style.Levels.OrderBy(item => item.Level)) {
                result.Add(result.Count == 0 ? level : level.InheritFrom(result[result.Count - 1]));
            }
            return result;
        }

        /// <summary>Gets the text type whose style a centered or smaller text type starts from, or the type itself.</summary>
        internal static LegacyPptTextType BaseTypeOf(LegacyPptTextType textType) => textType switch {
            LegacyPptTextType.CenterTitle => LegacyPptTextType.Title,
            LegacyPptTextType.CenterBody or LegacyPptTextType.HalfBody or LegacyPptTextType.QuarterBody =>
                LegacyPptTextType.Body,
            _ => textType
        };

        internal static LegacyPptTextMasterStyle? FindUsable(IReadOnlyList<LegacyPptTextMasterStyle> styles,
            LegacyPptTextType textType) => styles.FirstOrDefault(style =>
            style.TextType == textType && !style.IsTruncated && style.Levels.Count != 0);
    }
}
