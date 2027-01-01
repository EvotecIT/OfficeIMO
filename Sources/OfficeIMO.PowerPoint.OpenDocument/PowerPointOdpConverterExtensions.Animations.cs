using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    /// <summary>What was carried of the animations of a slide. An animation is one change of a shape, such as a move or a fade.</summary>
    private readonly record struct AnimationOutcome(int Converted, int Approximated, int Lost);

    /// <summary>The names of what an animation changes. The first entry of a name is the one that reading it gives.</summary>
    private static readonly (string PowerPoint, string Odp)[] AnimatedProperties = {
        ("style.visibility", "visibility"), ("ppt_x", "x"), ("ppt_y", "y"), ("ppt_w", "width"), ("ppt_h", "height"), ("r", "rotate"), ("ppt_r", "rotate"), ("style.rotation", "rotate"),
        ("style.opacity", "opacity"), ("ppt_c", "color"), ("style.color", "charColor"), ("fillcolor", "fillColor"), ("stroke.color", "lineColor"), ("fill.type", "fillStyle"),
        ("stroke.on", "lineStyle"), ("style.fontFamily", "charFontName"), ("style.fontSize", "charHeight"), ("style.fontWeight", "charWeight"), ("style.fontStyle", "charPosture"),
        ("style.textDecorationUnderline", "charUnderline"), ("xskew", "skewX"), ("yskew", "skewY")
    };

    /// <summary>How a shape is revealed or hidden: PowerPoint's filter, and the SMIL type, subtype and direction.</summary>
    private static readonly (string Filter, string Type, string? Subtype, bool Reverse)[] AnimationFilters = {
        ("fade", "fade", "crossfade", false), ("dissolve", "dissolve", null, false), ("wedge", "fanWipe", "centerTop", false),
        ("blinds(horizontal)", "blindsWipe", "horizontal", false), ("blinds(vertical)", "blindsWipe", "vertical", false),
        ("checkerboard(across)", "checkerBoardWipe", "across", false), ("checkerboard(down)", "checkerBoardWipe", "down", false),
        ("box(out)", "irisWipe", "rectangle", false), ("box(in)", "irisWipe", "rectangle", true), ("diamond(out)", "irisWipe", "diamond", false), ("diamond(in)", "irisWipe", "diamond", true),
        ("circle(out)", "ellipseWipe", "circle", false), ("circle(in)", "ellipseWipe", "circle", true), ("plus(out)", "fourBoxWipe", "cornersOut", false), ("plus(in)", "fourBoxWipe", "cornersOut", true),
        ("barn(outVertical)", "barnDoorWipe", "vertical", false), ("barn(inVertical)", "barnDoorWipe", "vertical", true),
        ("barn(outHorizontal)", "barnDoorWipe", "horizontal", false), ("barn(inHorizontal)", "barnDoorWipe", "horizontal", true),
        ("randombar(horizontal)", "randomBarWipe", "horizontal", false), ("randombar(vertical)", "randomBarWipe", "vertical", false),
        ("slide(fromLeft)", "slideWipe", "fromLeft", false), ("slide(fromTop)", "slideWipe", "fromTop", false), ("slide(fromRight)", "slideWipe", "fromRight", false), ("slide(fromBottom)", "slideWipe", "fromBottom", false),
        ("strips(downRight)", "waterfallWipe", "horizontalRight", false), ("strips(downLeft)", "waterfallWipe", "horizontalLeft", false),
        ("strips(upRight)", "waterfallWipe", "horizontalLeft", true), ("strips(upLeft)", "waterfallWipe", "horizontalRight", true),
        ("wheel(1)", "clockWipe", "clockwiseTwelve", false), ("wheel(2)", "pinWheelWipe", "twoBladeVertical", false), ("wheel(3)", "pinWheelWipe", "threeBlade", false),
        ("wheel(4)", "pinWheelWipe", "fourBlade", false), ("wheel(8)", "pinWheelWipe", "eightBlade", false),
        ("wipe(left)", "barWipe", "leftToRight", false), ("wipe(right)", "barWipe", "leftToRight", true), ("wipe(up)", "barWipe", "topToBottom", false), ("wipe(down)", "barWipe", "topToBottom", true)
    };

    private static readonly (string PowerPoint, string Odp)[] AnimationClasses = {
        ("entr", "entrance"), ("exit", "exit"), ("emph", "emphasis"), ("path", "motion-path"), ("verb", "ole-action"), ("mediacall", "media-call")
    };

    /// <summary>The numbers and names of effects, so that the lists of both programs name them.</summary>
    private static readonly (string Class, int Id, string Name)[] AnimationPresets = {
        ("entr", 1, "ooo-entrance-appear"), ("entr", 2, "ooo-entrance-fly-in"), ("entr", 3, "ooo-entrance-venetian-blinds"), ("entr", 4, "ooo-entrance-box"), ("entr", 5, "ooo-entrance-checkerboard"),
        ("entr", 6, "ooo-entrance-circle"), ("entr", 8, "ooo-entrance-diamond"), ("entr", 9, "ooo-entrance-dissolve-in"), ("entr", 10, "ooo-entrance-fade-in"), ("entr", 12, "ooo-entrance-peek-in"),
        ("entr", 13, "ooo-entrance-plus"), ("entr", 14, "ooo-entrance-random-bars"), ("entr", 16, "ooo-entrance-split"), ("entr", 18, "ooo-entrance-diagonal-squares"), ("entr", 20, "ooo-entrance-wedge"),
        ("entr", 21, "ooo-entrance-wheel"), ("entr", 22, "ooo-entrance-wipe"), ("entr", 23, "ooo-entrance-zoom"),
        ("exit", 1, "ooo-exit-disappear"), ("exit", 2, "ooo-exit-fly-out"), ("exit", 3, "ooo-exit-venetian-blinds"), ("exit", 4, "ooo-exit-box"), ("exit", 5, "ooo-exit-checkerboard"), ("exit", 6, "ooo-exit-circle"),
        ("exit", 8, "ooo-exit-diamond"), ("exit", 9, "ooo-exit-dissolve"), ("exit", 10, "ooo-exit-fade-out"), ("exit", 12, "ooo-exit-peek-out"), ("exit", 13, "ooo-exit-plus"), ("exit", 14, "ooo-exit-random-bars"),
        ("exit", 16, "ooo-exit-split"), ("exit", 18, "ooo-exit-diagonal-squares"), ("exit", 20, "ooo-exit-wedge"), ("exit", 21, "ooo-exit-wheel"), ("exit", 22, "ooo-exit-wipe"), ("exit", 23, "ooo-exit-zoom"),
        ("emph", 1, "ooo-emphasis-fill-color"), ("emph", 3, "ooo-emphasis-font-color"), ("emph", 6, "ooo-emphasis-grow-and-shrink"), ("emph", 7, "ooo-emphasis-line-color"), ("emph", 8, "ooo-emphasis-spin"),
        ("emph", 9, "ooo-emphasis-transparency")
    };

    // Effects that the table above does not name keep PowerPoint's number behind this.
    private const string NumberedPreset = "ooxml-";

    private static readonly (int PowerPoint, string Odp)[] AnimationDirections = {
        (1, "from-top"), (2, "from-right"), (3, "from-top-right"), (4, "from-bottom"), (6, "from-bottom-right"), (8, "from-left"), (9, "from-top-left"), (12, "from-bottom-left"),
        (5, "vertical"), (10, "horizontal"), (16, "in"), (32, "out"), (21, "vertical-in"), (26, "horizontal-in"), (37, "vertical-out"), (42, "horizontal-out")
    };

    private static readonly Regex OdpAnimatedSizeName = new(@"\b(?:x|y|width|height)\b", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    private static string ToOdpAnimationFormula(string value) =>
        value.Replace("#ppt_x", "x").Replace("#ppt_y", "y").Replace("#ppt_w", "width").Replace("#ppt_h", "height")
            .Replace("ppt_x", "x").Replace("ppt_y", "y").Replace("ppt_w", "width").Replace("ppt_h", "height");

    private static string ToPowerPointAnimationFormula(string value) => OdpAnimatedSizeName.Replace(value, static match => match.Value switch {
        "x" => "#ppt_x", "y" => "#ppt_y", "width" => "#ppt_w", _ => "#ppt_h"
    });

    private static string AnimationNumber(double value) => value.ToString("0.######", CultureInfo.InvariantCulture);

    private static bool TryReadAnimationNumber(string? text, out double value) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out value) && !double.IsNaN(value) && !double.IsInfinity(value);

    /// <summary>Reads a length of time: a number of hours, minutes, seconds or milliseconds, a clock, or the form of XML Schema.</summary>
    private static bool TryReadAnimationTime(string? text, out long milliseconds) {
        milliseconds = 0;
        text = text?.Trim();
        if (string.IsNullOrEmpty(text)) return false;
        double seconds;
        if (text![0] == 'P') {
            try { seconds = XmlConvert.ToTimeSpan(text).TotalSeconds; }
            catch (Exception exception) when (exception is FormatException or OverflowException) { return false; }
        } else if (text.IndexOf(':') >= 0) {
            seconds = 0D;
            foreach (string part in text.Split(':')) {
                if (!TryReadAnimationNumber(part, out double value)) return false;
                seconds = seconds * 60D + value;
            }
        } else {
            (string digits, double unit) = text.EndsWith("ms", StringComparison.Ordinal) ? (text.Substring(0, text.Length - 2), 0.001D)
                : text.EndsWith("min", StringComparison.Ordinal) ? (text.Substring(0, text.Length - 3), 60D)
                : text.EndsWith("h", StringComparison.Ordinal) ? (text.Substring(0, text.Length - 1), 3600D)
                : (text.TrimEnd('s'), 1D);
            if (!TryReadAnimationNumber(digits, out seconds)) return false;
            seconds *= unit;
        }
        if (seconds < 0D || seconds > int.MaxValue / 1000D) return false;
        milliseconds = (long)Math.Round(seconds * 1000D);
        return true;
    }
}
