using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>The facts read-only passes look up for every style of a styles part.</summary>
internal static class WordStyleDefinitionsReader {
    /// <summary>One top-level <c>w:style</c>. Each fact mirrors the first matching child.</summary>
    internal sealed class StyleDefinition {
        internal StyleDefinition(OfficeXmlNode style) {
            Node = style;
            StyleId = style.WAttr("styleId");
            Type = style.WAttr("type");
            IsDefault = WordXml.ParseOnOff(style.WAttr("default")) == true;
            Name = style.WChild("name").WVal();
            BasedOn = style.WChild("basedOn").WVal();
            LinkedStyle = style.WChild("link").WVal();
            NextStyle = style.WChild("next").WVal();
            IsCustom = WordXml.ParseOnOff(style.WAttr("customStyle")) == true;
            IsPrimary = style.WChild("qFormat").Exists;
        }

        /// <summary>The style element.</summary>
        internal OfficeXmlNode Node { get; }

        internal string? StyleId { get; }
        internal string? Type { get; }
        internal bool IsDefault { get; }
        internal string? Name { get; }
        internal string? BasedOn { get; }
        internal string? LinkedStyle { get; }
        internal string? NextStyle { get; }
        internal bool IsCustom { get; }
        internal bool IsPrimary { get; }
        internal bool IsParagraphStyle => string.Equals(Type, "paragraph", StringComparison.Ordinal);

        /// <summary>Whether this style applies to <paramref name="type"/>; a style without a type matches any.</summary>
        internal bool Matches(string type) => Type == null || string.Equals(Type, type, StringComparison.Ordinal);
    }
}
