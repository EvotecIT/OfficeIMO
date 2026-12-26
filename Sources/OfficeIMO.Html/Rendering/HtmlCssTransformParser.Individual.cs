
namespace OfficeIMO.Html;

internal static partial class HtmlCssTransformParser {
    /// <summary>Turns the <c>rotate</c> property into the transform function it is defined by; empty for none.</summary>
    internal static bool TryParseIndividualRotate(string value, out string transformFunction) {
        transformFunction = string.Empty;
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized.Length == 0 || normalized == "none") return true;
        IReadOnlyList<string> parts = HtmlRenderCssValues.SplitWhitespace(normalized);
        int angle = -1;
        for (int index = 0; index < parts.Count; index++) {
            if (parts[index] != "0" && TryAngle(parts[index], out _)) angle = index;
        }
        if (parts.Count == 1 && angle < 0 && TryAngle(parts[0], out _)) angle = 0;
        if (angle < 0) return false;
        string[] axis = parts.Where((_, index) => index != angle).ToArray();
        if (axis.Length == 0) transformFunction = "rotate(" + parts[angle] + ")";
        else if (axis.Length == 1 && axis[0] is "x" or "y" or "z") transformFunction = "rotate" + axis[0] + "(" + parts[angle] + ")";
        else if (axis.Length == 3 && axis.All(item => TryNumber(item, out _))) transformFunction = "rotate3d(" + string.Join(",", axis) + "," + parts[angle] + ")";
        else return false;
        return true;
    }

    /// <summary>Turns the <c>translate</c> property into the transform function it is defined by; empty for none.</summary>
    internal static bool TryParseIndividualTranslate(string value, out string transformFunction) {
        transformFunction = string.Empty;
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized.Length == 0 || normalized == "none") return true;
        IReadOnlyList<string> parts = HtmlRenderCssValues.SplitWhitespace(normalized);
        if (parts.Count is < 1 or > 3 || parts.Any(part => !TryLength(part, 100D, 16D, 16D, 100D, 100D, 100D, 100D, out _))) return false;
        transformFunction = (parts.Count == 3 ? "translate3d(" : "translate(") + string.Join(",", parts) + ")";
        return true;
    }
}
