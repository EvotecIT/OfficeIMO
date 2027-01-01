using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointEffectiveRunStyleResolver {
        // Zero is an authored reset and must stop inheritance just like a nonzero value.
        internal static double? ResolveCharacterSpacingPoints(PowerPointTextRun run,
            PowerPointParagraph paragraph, PowerPointTextBox textBox,
            IDictionary<int, int?>? inheritedSpacingByLevel = null) {
            int? spacing = ResolveValue(ResolveDirectSources(run, paragraph, TextBoxListStyle(textBox),
                includeParagraphMark: false), static source => source.Int32Attribute("spc"));
            if (spacing.HasValue) return spacing.Value / 100D;

            int level = ParagraphLevel(paragraph.PropertiesElement);
            if (inheritedSpacingByLevel != null && inheritedSpacingByLevel.TryGetValue(level, out spacing))
                return spacing.HasValue ? spacing.Value / 100D : (double?)null;

            spacing = ResolveValue(InheritedRunPropertySources(textBox, level), static source => source.Int32Attribute("spc"));
            if (inheritedSpacingByLevel != null) inheritedSpacingByLevel[level] = spacing;
            return spacing.HasValue ? spacing.Value / 100D : (double?)null;
        }

        /// <summary>A character attribute of a run, including what its paragraph, list styles, placeholder and master supply.</summary>
        internal static string? ResolveRunAttribute(PowerPointTextRun run, PowerPointParagraph paragraph, PowerPointTextBox textBox, string attribute) =>
            ResolveAttribute(ResolveDirectSources(run, paragraph, TextBoxListStyle(textBox), includeParagraphMark: false), attribute)
                ?? ResolveAttribute(InheritedRunPropertySources(textBox, ParagraphLevel(paragraph.PropertiesElement)), attribute);

        private static List<OfficeXmlNode> InheritedRunPropertySources(PowerPointTextBox textBox, int level) {
            var sources = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode inherited in EnumerateTextColorShapes(textBox).Skip(1))
                AddPlaceholderDefaults(sources, inherited, level);
            sources.AddRange(FindInheritedRunProperties(TextBoxMasterStyle(textBox), TextBoxSlide(textBox), level));
            return sources;
        }
    }
}
