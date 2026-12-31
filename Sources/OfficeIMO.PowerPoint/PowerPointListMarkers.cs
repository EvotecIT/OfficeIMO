using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

/// <summary>What a shape's placeholder element says about the layout and master placeholders it follows.</summary>
internal readonly record struct PowerPointPlaceholderKey {
    internal PowerPointPlaceholderKey(string? type, uint index) {
        Exists = true;
        Type = type;
        Index = index;
    }

    internal static PowerPointPlaceholderKey Of(OfficeXmlNode placeholder) =>
        placeholder.IsNone ? default : new PowerPointPlaceholderKey(placeholder.Attribute("type"), placeholder.UInt32Attribute("idx") ?? 0U);

    /// <summary>Whether the shape is a placeholder.</summary>
    internal bool Exists { get; }
    internal string? Type { get; }
    internal uint Index { get; }
}

/// <summary>
/// The bullets and numbering text takes from one layout and its master when neither the paragraph nor its shape sets them.
/// Every placeholder and level is resolved once, so one instance serves all slides of the layout during a read.
/// </summary>
internal sealed class PowerPointInheritedListMarkers {
    private const int HighestLevel = 8;
    private readonly OfficeXmlNode _layout, _master, _presentationDefaults;
    private readonly Dictionary<(PowerPointPlaceholderKey Placeholder, int Level), PowerPointEffectiveParagraphStyle> _resolved = new();

    /// <summary>Takes the root elements of the layout and master and the presentation's default text style; any may be none.</summary>
    internal PowerPointInheritedListMarkers(OfficeXmlNode layout, OfficeXmlNode master, OfficeXmlNode presentationDefaults) {
        _layout = layout;
        _master = master;
        _presentationDefaults = presentationDefaults;
    }

    /// <summary>The formatting that chooses the marker of a level, or null for a title or subtitle, which is not a list.</summary>
    internal PowerPointEffectiveParagraphStyle? Resolve(PowerPointPlaceholderKey placeholder, OfficeXmlNode listStyle, int level) {
        if (placeholder.Type is "title" or "ctrTitle") return null;
        if (level is < 0 or > HighestLevel) level = -1;
        if (listStyle.Exists && listStyle.FirstChild.Exists
            && PowerPointEffectiveRunStyleResolver.ResolveListStyleFormatting(listStyle, level) is { StatesBullet: true } own) return own;
        if (placeholder.Type == "subTitle") return null;
        if (!_resolved.TryGetValue((placeholder, level), out PowerPointEffectiveParagraphStyle? style)) {
            style = PowerPointEffectiveRunStyleResolver.ResolveInheritedParagraphFormatting(placeholder, level, _layout, _master, _presentationDefaults);
            _resolved.Add((placeholder, level), style);
        }
        return style;
    }
}

/// <summary>The inherited list markers of a loaded presentation, by layout, for one read of its slides.</summary>
internal sealed class PowerPointListMarkers {
    private readonly Dictionary<PowerPointPartRef, PowerPointInheritedListMarkers> _layouts = new();
    private PowerPointPartRef _slide;
    private PowerPointInheritedListMarkers? _slideMarkers;

    internal PowerPointInheritedListMarkers For(PowerPointPartRef slide) {
        // The shapes of a slide are read together.
        if (_slideMarkers != null && slide.Equals(_slide)) return _slideMarkers;
        PowerPointPartRef layout = slide.IsNone ? default : slide.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType);
        if (!_layouts.TryGetValue(layout, out PowerPointInheritedListMarkers? markers)) {
            PowerPointPartRef master = layout.IsNone ? default : layout.RelatedPart(PowerPointPartRef.SlideMasterRelationshipType);
            markers = new PowerPointInheritedListMarkers(layout.Root, master.Root, PowerPointEffectiveRunStyleResolver.PresentationTextDefaults(slide));
            _layouts.Add(layout, markers);
        }
        _slide = slide;
        return _slideMarkers = markers;
    }
}
