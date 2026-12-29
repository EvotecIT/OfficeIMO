using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

/// <summary>
/// The color map of a master: which theme slots text and background take their colors from. A dark design keeps its dark
/// color in <c>dk1</c> and its light one in <c>lt1</c>, as PowerPoint's built-in table styles expect, and the map turns
/// the two around for the slides.
/// </summary>
internal static class PowerPointColorMap {
    /// <summary>The theme slot behind <paramref name="name"/>, one of <c>tx1</c>, <c>bg1</c>, <c>tx2</c> and <c>bg2</c>.</summary>
    internal static string Slot(OfficeXmlNode map, string name) {
        string? slot = map.IsNone ? null : map.Attribute(name);
        if (!string.IsNullOrEmpty(slot)) return slot!;
        return name switch { "tx1" => "dk1", "bg1" => "lt1", "tx2" => "dk2", _ => "lt2" };
    }

    /// <summary>The map of a master's root element.</summary>
    internal static OfficeXmlNode Of(OfficeXmlNode masterRoot) => masterRoot.Child(OfficeXmlNamespaces.PresentationML, "clrMap");

    /// <summary>The mapped name for a theme slot name, so slide content follows the map; other names stay.</summary>
    internal static string Mapped(string slot) => slot switch { "dk1" => "tx1", "lt1" => "bg1", "dk2" => "tx2", "lt2" => "bg2", _ => slot };

    /// <summary>Points text at the light slots and backgrounds at the dark ones, or the other way around.</summary>
    internal static void SetDark(OfficeXmlNode masterRoot, bool dark) {
        OfficeXmlNode map = Of(masterRoot);
        if (map.IsNone) return;
        map.SetAttribute("bg1", dark ? "dk1" : "lt1");
        map.SetAttribute("tx1", dark ? "lt1" : "dk1");
        map.SetAttribute("bg2", dark ? "dk2" : "lt2");
        map.SetAttribute("tx2", dark ? "lt2" : "dk2");
    }

    /// <summary>
    /// Makes a loaded deck fit for a design of the other kind: exchanges the dark and light slots in the maps of the master and
    /// of its layouts and slides. Content that names a slot itself, as text of earlier versions does, first gets the name that
    /// means the slot now, so it stays text or background. The colors of a shape's style keep their slots, as in PowerPoint.
    /// </summary>
    internal static void Turn(PowerPointPartRef presentation, PowerPointPartRef master) {
        OfficeXmlNode masterMap = Of(master.Root);
        if (masterMap.IsNone) return;
        List<PowerPointPartRef> layouts = master.RelatedParts(PowerPointPartRef.SlideLayoutRelationshipType).ToList();
        var parts = new List<PowerPointPartRef> { master };
        parts.AddRange(layouts);
        parts.AddRange(presentation.RelatedParts(PowerPointPartRef.SlideRelationshipType)
            .Where(slide => layouts.Contains(slide.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType))));
        var maps = new List<OfficeXmlNode> { masterMap };
        foreach (PowerPointPartRef part in parts) {
            OfficeXmlNode own = part.Root.Child(OfficeXmlNamespaces.PresentationML, "clrMapOvr").Child(OfficeXmlNamespaces.DrawingML, "overrideClrMapping");
            if (own.Exists) maps.Add(own);
            OfficeXmlNode map = PowerPointThemeScope.For(part).ColorMap;
            NameByUse(part, map);
            foreach (PowerPointPartRef chart in part.RelatedParts(PowerPointDocument.AuthoredChartRelationship)) NameByUse(chart, map);
        }
        foreach (OfficeXmlNode map in maps) {
            foreach (string name in new[] { "bg1", "tx1", "bg2", "tx2" }) {
                map.SetAttribute(name, Slot(map, name) switch { "dk1" => "lt1", "lt1" => "dk1", "dk2" => "lt2", "lt2" => "dk2", string other => other });
            }
        }
        // Colors a slide or layout has of its own trade places with the map, so it looks as before.
        foreach (PowerPointPartRef part in parts) {
            PowerPointPartRef themeOverride = part.RelatedPart(PowerPointPartRef.ThemeOverrideRelationshipType);
            OfficeXmlNode colors = themeOverride.IsNone ? default : themeOverride.Root.Child(OfficeXmlNamespaces.DrawingML, "clrScheme");
            if (colors.Exists) {
                Exchange(colors.Child(OfficeXmlNamespaces.DrawingML, "dk1"), colors.Child(OfficeXmlNamespaces.DrawingML, "lt1"));
                Exchange(colors.Child(OfficeXmlNamespaces.DrawingML, "dk2"), colors.Child(OfficeXmlNamespaces.DrawingML, "lt2"));
                themeOverride.MarkEdited();
            }
            part.MarkEdited();
        }
    }

    private static void Exchange(OfficeXmlNode first, OfficeXmlNode second) {
        OfficeXmlNode firstColor = first.FirstChild, secondColor = second.FirstChild;
        if (firstColor.IsNone || secondColor.IsNone) return;
        first.InsertBefore(secondColor.Clone(), firstColor);
        second.InsertBefore(firstColor.Clone(), secondColor);
        firstColor.Remove();
        secondColor.Remove();
    }

    private static void NameByUse(PowerPointPartRef part, OfficeXmlNode map) {
        bool changed = false;
        foreach (OfficeXmlNode color in part.Root.Descendants(OfficeXmlNamespaces.DrawingML, "schemeClr")) {
            if (color.Attribute("val") is not ("dk1" or "lt1" or "dk2" or "lt2") || color.Parent.LocalName is "fontRef" or "lnRef" or "fillRef" or "effectRef") continue;
            string slot = color.Attribute("val")!;
            string? name = new[] { "tx1", "bg1", "tx2", "bg2" }.FirstOrDefault(candidate => Slot(map, candidate) == slot);
            if (name == null) continue;
            color.SetAttribute("val", name);
            changed = true;
        }
        if (changed) part.MarkEdited();
    }
}
