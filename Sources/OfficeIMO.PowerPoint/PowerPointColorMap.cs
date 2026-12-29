using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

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
}
