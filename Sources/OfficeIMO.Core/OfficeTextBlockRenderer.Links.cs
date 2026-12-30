using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeTextBlockRenderer {
    internal static bool AppendSvgRichTextLinkStart(StringBuilder builder, string? target, string? label = null) {
        if (!OfficeDrawingLinkPolicy.TryNormalize(target, out string uri)) return false;
        builder.Append("<a").AppendAttribute("href", uri);
        if (label != null) builder.AppendAttribute("aria-label", label);
        builder.Append('>');
        return true;
    }
}
