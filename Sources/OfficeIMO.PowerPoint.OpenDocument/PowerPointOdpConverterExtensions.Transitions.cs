using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    private static readonly XName OdpPageProperties = OdfNamespaces.Style + "drawing-page-properties";

    /// <summary>
    /// How ODP names a PowerPoint transition: the SMIL type, subtype and direction, and the older style name for programs that read
    /// only that. The first entry of a SMIL transition or style is the one that reading it gives.
    /// </summary>
    private static readonly (PowerPointSlideTransition Transition, string? Type, string? Subtype, bool Reverse, string? Style)[] OdpTransitions = {
        (PowerPointSlideTransition.Cut, null, null, false, "none"),
        (PowerPointSlideTransition.Fade, "fade", "crossfade", false, null),
        (PowerPointSlideTransition.FadeThroughBlack, "fade", "fadeOverColor", false, null),
        (PowerPointSlideTransition.Wipe, "barWipe", "leftToRight", true, "fade-from-right"),
        (PowerPointSlideTransition.WipeRight, "barWipe", "leftToRight", false, "fade-from-left"),
        (PowerPointSlideTransition.WipeUp, "barWipe", "topToBottom", true, "fade-from-bottom"),
        (PowerPointSlideTransition.WipeDown, "barWipe", "topToBottom", false, "fade-from-top"),
        (PowerPointSlideTransition.BlindsVertical, "blindsWipe", "vertical", false, "vertical-stripes"),
        (PowerPointSlideTransition.BlindsHorizontal, "blindsWipe", "horizontal", false, "horizontal-stripes"),
        (PowerPointSlideTransition.CheckerHorizontal, "checkerBoardWipe", "across", false, "horizontal-checkerboard"),
        (PowerPointSlideTransition.CheckerVertical, "checkerBoardWipe", "down", false, "vertical-checkerboard"),
        (PowerPointSlideTransition.CombHorizontal, "pushWipe", "combHorizontal", false, "interlocking-horizontal-left"),
        (PowerPointSlideTransition.CombVertical, "pushWipe", "combVertical", false, "interlocking-vertical-top"),
        (PowerPointSlideTransition.PushUp, "pushWipe", "fromBottom", false, "roll-from-bottom"),
        (PowerPointSlideTransition.PushDown, "pushWipe", "fromTop", false, "roll-from-top"),
        (PowerPointSlideTransition.PushLeft, "pushWipe", "fromRight", false, "roll-from-right"),
        (PowerPointSlideTransition.PushRight, "pushWipe", "fromLeft", false, "roll-from-left"),
        (PowerPointSlideTransition.CoverLeft, "slideWipe", "fromRight", false, "move-from-right"),
        (PowerPointSlideTransition.CoverUp, "slideWipe", "fromBottom", false, "move-from-bottom"),
        (PowerPointSlideTransition.CoverRight, "slideWipe", "fromLeft", false, "move-from-left"),
        (PowerPointSlideTransition.CoverDown, "slideWipe", "fromTop", false, "move-from-top"),
        (PowerPointSlideTransition.CoverLeftUp, null, null, false, "move-from-lowerright"),
        (PowerPointSlideTransition.CoverRightUp, null, null, false, "move-from-lowerleft"),
        (PowerPointSlideTransition.CoverLeftDown, null, null, false, "move-from-upperright"),
        (PowerPointSlideTransition.CoverRightDown, null, null, false, "move-from-upperleft"),
        (PowerPointSlideTransition.UncoverLeft, "slideWipe", "fromLeft", true, "uncover-to-left"),
        (PowerPointSlideTransition.UncoverUp, "slideWipe", "fromTop", true, "uncover-to-top"),
        (PowerPointSlideTransition.UncoverRight, "slideWipe", "fromRight", true, "uncover-to-right"),
        (PowerPointSlideTransition.UncoverDown, "slideWipe", "fromBottom", true, "uncover-to-bottom"),
        (PowerPointSlideTransition.UncoverLeftUp, null, null, false, "uncover-to-upperleft"),
        (PowerPointSlideTransition.UncoverRightUp, null, null, false, "uncover-to-upperright"),
        (PowerPointSlideTransition.UncoverLeftDown, null, null, false, "uncover-to-lowerleft"),
        (PowerPointSlideTransition.UncoverRightDown, null, null, false, "uncover-to-lowerright"),
        (PowerPointSlideTransition.Dissolve, "dissolve", null, false, "dissolve"),
        (PowerPointSlideTransition.Random, "random", null, false, "random"),
        (PowerPointSlideTransition.RandomBarsHorizontal, "randomBarWipe", "horizontal", false, "horizontal-lines"),
        (PowerPointSlideTransition.RandomBarsVertical, "randomBarWipe", "vertical", false, "vertical-lines"),
        (PowerPointSlideTransition.StripsRightDown, "waterfallWipe", "horizontalRight", false, "fade-from-upperleft"),
        (PowerPointSlideTransition.StripsLeftDown, "waterfallWipe", "horizontalLeft", false, "fade-from-upperright"),
        (PowerPointSlideTransition.StripsRightUp, "waterfallWipe", "horizontalLeft", true, "fade-from-lowerleft"),
        (PowerPointSlideTransition.StripsLeftUp, "waterfallWipe", "horizontalRight", true, "fade-from-lowerright"),
        (PowerPointSlideTransition.BoxOut, "irisWipe", "rectangle", false, "open"),
        (PowerPointSlideTransition.BoxIn, "irisWipe", "rectangle", true, "close"),
        (PowerPointSlideTransition.SplitVerticalOut, "barnDoorWipe", "vertical", false, "open-vertical"),
        (PowerPointSlideTransition.SplitVerticalIn, "barnDoorWipe", "vertical", true, "close-vertical"),
        (PowerPointSlideTransition.SplitHorizontalOut, "barnDoorWipe", "horizontal", false, "open-horizontal"),
        (PowerPointSlideTransition.SplitHorizontalIn, "barnDoorWipe", "horizontal", true, "close-horizontal"),
        (PowerPointSlideTransition.Diamond, "irisWipe", "diamond", false, "fade-from-center"),
        (PowerPointSlideTransition.Circle, "ellipseWipe", "circle", false, "fade-from-center"),
        (PowerPointSlideTransition.Plus, "fourBoxWipe", "cornersOut", false, "fade-from-center"),
        (PowerPointSlideTransition.Wedge, "fanWipe", "centerTop", false, "clockwise"),
        (PowerPointSlideTransition.WheelOneSpoke, "clockWipe", "clockwiseTwelve", false, "clockwise"),
        (PowerPointSlideTransition.WheelTwoSpokes, "pinWheelWipe", "twoBladeVertical", false, "clockwise"),
        (PowerPointSlideTransition.WheelThreeSpokes, "pinWheelWipe", "threeBlade", false, "clockwise"),
        (PowerPointSlideTransition.WheelFourSpokes, "pinWheelWipe", "fourBlade", false, "clockwise"),
        (PowerPointSlideTransition.WheelEightSpokes, "pinWheelWipe", "eightBlade", false, "clockwise"),
        (PowerPointSlideTransition.Newsflash, "zoom", "rotateIn", false, "fly-away")
    };

    /// <summary>What a slide change keeps: whether it has an effect, whether that is another one, and whether its timing differs.</summary>
    private readonly struct TransitionOutcome {
        internal TransitionOutcome(bool mapped, bool approximated, bool timingLost) { Mapped = mapped; Approximated = approximated; TimingLost = timingLost; }
        internal bool Mapped { get; }
        internal bool Approximated { get; }
        internal bool TimingLost { get; }
    }

    private static TransitionOutcome MapTransition(PowerPointSlide source, OdpSlide target) {
        OfficeXmlNode node = source.GetTransitionNode();
        if (node.IsNone) return default;
        PowerPointSlideTransition transition = source.Transition;
        // An effect that cannot be read leaves the plain change of slides.
        bool unknown = transition == PowerPointSlideTransition.None &&
            node.Children().ToList().Any(static child => child.LocalName is not ("sndAc" or "extLst"));
        bool effect = transition != PowerPointSlideTransition.None || unknown, approximated = unknown;
        bool? onClick = source.TransitionAdvanceOnClick;
        double? after = source.TransitionAdvanceAfterSeconds;
        bool timingLost = onClick == false || node.Child(Presentation, "sndAc").Exists;
        if (!effect && after == null) return new TransitionOutcome(false, false, timingLost);

        Write("transition-type", after == null ? "manual" : "automatic");
        if (after is { } seconds) Write("duration", XmlConvert.ToString(TimeSpan.FromSeconds(seconds)));
        if (!effect) return new TransitionOutcome(false, false, timingLost);
        int index = Array.FindIndex(OdpTransitions, entry => entry.Transition == transition);
        if (index < 0) {
            approximated = true;
            index = Array.FindIndex(OdpTransitions, static entry => entry.Transition == PowerPointSlideTransition.Fade);
        }
        var mapped = OdpTransitions[index];
        Write("transition-style", mapped.Style);
        if (mapped.Type != null) {
            target.WritePageProperty(OdfNamespaces.Smil + "type", mapped.Type);
            target.WritePageProperty(OdfNamespaces.Smil + "subtype", mapped.Subtype);
            if (mapped.Reverse) target.WritePageProperty(OdfNamespaces.Smil + "direction", "reverse");
            if (transition == PowerPointSlideTransition.FadeThroughBlack) target.WritePageProperty(OdfNamespaces.Smil + "fadeColor", "#000000");
        } else if (Array.FindIndex(OdpTransitions, entry => entry.Style == mapped.Style) != index) approximated = true;
        // PowerPoint states an exact length next to the speed, which ODP cannot.
        double? length = source.TransitionDurationSeconds;
        PowerPointSlideTransitionSpeed speed = source.TransitionSpeed ?? (length is { } exact
            ? exact > 1.5D ? PowerPointSlideTransitionSpeed.Slow : exact > 0.6D ? PowerPointSlideTransitionSpeed.Medium : PowerPointSlideTransitionSpeed.Fast
            : PowerPointSlideTransitionSpeed.Fast);
        Write("transition-speed", speed switch { PowerPointSlideTransitionSpeed.Slow => "slow", PowerPointSlideTransitionSpeed.Medium => "medium", _ => "fast" });
        return new TransitionOutcome(true, approximated || length != null, timingLost);

        void Write(string name, string? value) => target.WritePageProperty(OdfNamespaces.Presentation + name, value);
    }

    private static TransitionOutcome MapTransition(OdpDocument document, OdpSlide source, PowerPointSlide target, out bool unsupported) {
        unsupported = false;
        XElement? properties = EffectiveOdfStyleProperties(document, OdfStyleFamily.DrawingPage,
            (string?)source.Element.Attribute(OdfNamespaces.Draw + "style-name"), OdpPageProperties);
        if (properties == null) return default;
        string? Read(string name) => (string?)properties.Attribute(OdfNamespaces.Presentation + name);
        string? type = (string?)properties.Attribute(OdfNamespaces.Smil + "type"), style = Read("transition-style")?.Trim(), kind = Read("transition-type");
        bool approximated = false, timingLost = false;
        PowerPointSlideTransition? transition = null;
        if (!string.IsNullOrWhiteSpace(type)) {
            string? subtype = (string?)properties.Attribute(OdfNamespaces.Smil + "subtype");
            bool reverse = (string?)properties.Attribute(OdfNamespaces.Smil + "direction") == "reverse";
            transition = Find(entry => entry.Type == type && entry.Subtype == subtype && entry.Reverse == reverse);
            if (transition == PowerPointSlideTransition.FadeThroughBlack && OdfColor.TryParse((string?)properties.Attribute(OdfNamespaces.Smil + "fadeColor") ?? "#000000", out OdfColor color) &&
                OfficeColor.Parse(color.ToString()) is { } fade && fade.R + fade.G + fade.B != 0) approximated = true;
            if (transition == null) {
                transition = Find(entry => entry.Type == type);
                approximated = true;
            }
        }
        if (transition == null && !string.IsNullOrEmpty(style)) {
            transition = Find(entry => entry.Style == style);
            // Several effects of PowerPoint share these names, and some files hold names the standard does not have.
            if (transition == null) {
                transition = style!.IndexOf("fade", StringComparison.OrdinalIgnoreCase) >= 0 ? PowerPointSlideTransition.Fade
                    : style.IndexOf("wipe", StringComparison.OrdinalIgnoreCase) >= 0 ? PowerPointSlideTransition.Wipe
                    : style.IndexOf("cut", StringComparison.OrdinalIgnoreCase) >= 0 ? PowerPointSlideTransition.Cut : null;
                approximated = !string.Equals(style, "fade", StringComparison.OrdinalIgnoreCase) && !string.Equals(style, "wipe", StringComparison.OrdinalIgnoreCase);
            }
            unsupported = transition == null;
        } else unsupported = transition == null && !string.IsNullOrWhiteSpace(type);
        // Without an effect the slide still moves on by itself.
        TimeSpan? duration = null;
        if (Read("duration") is { } lexical) {
            try { duration = XmlConvert.ToTimeSpan(lexical); } catch (Exception exception) when (exception is FormatException or OverflowException) { timingLost = true; }
        }
        bool automatic = kind is "automatic" or "semi-automatic" && duration != null;
        if (kind is not (null or "manual" or "automatic" or "semi-automatic")) unsupported |= transition == null;
        if (transition is { } mapped) target.Transition = mapped;
        bool advances = automatic && duration is { } shown && shown >= TimeSpan.Zero && shown.TotalMilliseconds <= uint.MaxValue;
        if (advances) {
            target.EnsureTransitionNode();
            target.TransitionAdvanceAfterSeconds = duration!.Value.TotalSeconds;
        } else if (automatic) timingLost = true;
        if (transition is not (null or PowerPointSlideTransition.Cut)) target.TransitionSpeed = Read("transition-speed") switch {
            "slow" => PowerPointSlideTransitionSpeed.Slow, "fast" => PowerPointSlideTransitionSpeed.Fast, "medium" => PowerPointSlideTransitionSpeed.Medium, _ => null
        };
        return new TransitionOutcome(transition is not null || advances, approximated, timingLost);

        static PowerPointSlideTransition? Find(Predicate<(PowerPointSlideTransition Transition, string? Type, string? Subtype, bool Reverse, string? Style)> matches) =>
            Array.FindIndex(OdpTransitions, matches) is >= 0 and int index ? OdpTransitions[index].Transition : null;
    }
}
