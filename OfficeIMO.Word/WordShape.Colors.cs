using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordShape {
    private static readonly HashSet<string> DrawingFillChoices = new(StringComparer.Ordinal) {
        "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"
    };
    private static readonly OfficeXmlChildOrder ShapePropertiesOrder = new(
        new[] { WordXml.A, WordXml.A, WordXml.A, WordXml.A, WordXml.A, WordXml.A, WordXml.A, WordXml.A, WordXml.A, WordXml.A },
        new[] { "xfrm", "prstGeom", "custGeom", "noFill", "solidFill", "gradFill", "pattFill", "blipFill", "grpFill", "ln" },
        new[] { 0, 1, 1, 2, 2, 2, 2, 2, 2, 3 });

    internal string FillColorValue => ReadLiteralShapeColor(stroke: false) ?? string.Empty;
    internal string? StrokeColorValue => ReadLiteralShapeColor(stroke: true);

    /// <summary>Gets or sets the resolved fill color, retaining DrawingML theme references.</summary>
    public OfficeColor FillColor {
        get => ReadShapeColor(stroke: false);
        set => SetShapeColor(value, stroke: false);
    }

    /// <summary>Gets or sets the resolved outline color, retaining DrawingML theme references.</summary>
    public OfficeColor StrokeColor {
        get => ReadShapeColor(stroke: true);
        set => SetShapeColor(value, stroke: true);
    }

    private OfficeXmlNode DrawingShapeProperties => DrawingShapeNode.Elements(WordXml.Wps, "spPr").FirstOrDefault();

    private OfficeColor ReadShapeColor(bool stroke) {
        OfficeXmlNode properties = DrawingShapeProperties;
        if (!properties.IsNone) {
            if (stroke) properties = properties.Child(WordXml.A, "ln");
            OfficeXmlNode fill = properties.Child(WordXml.A, "solidFill");
            if (fill.IsNone) return OfficeColor.Transparent;
            OfficeColor? resolved = OfficeXmlThemeColors.ResolveColor(fill, ReadShapeColorScheme());
            if (resolved.HasValue) return resolved.Value;
            OfficeXmlNode scheme = fill.Child(WordXml.A, "schemeClr");
            return scheme.FirstChild.IsNone && WordRunColor.ReadRole(scheme.Attribute("val")) is { } role
                ? role.Resolve(_document.EffectiveCreationTheme) : OfficeColor.Transparent;
        }
        string? value = VmlShapeNode.Attribute(stroke ? "strokecolor" : "fillcolor");
        return value is { Length: > 0 } ? OfficeColor.Parse(NormalizeHexNoHash(value)) : OfficeColor.Transparent;
    }

    private string? ReadLiteralShapeColor(bool stroke) {
        OfficeColor color = ReadShapeColor(stroke);
        return color == OfficeColor.Transparent ? null : color.ToRgbHex();
    }

    private void SetShapeColor(OfficeColor color, bool stroke) {
        OfficeXmlNode properties = DrawingShapeProperties;
        if (properties.IsNone) {
            OfficeColor literal = ResolveShapeColor(color);
            string? name = stroke ? "strokecolor" : VmlShapeNode.LocalName == "line" ? null : "fillcolor";
            if (name != null) VmlShapeNode.SetAttribute(name, "#" + literal.ToRgbHex());
        } else {
            if (stroke) properties = properties.GetOrAddChild(WordXml.A, "ln", ShapePropertiesOrder);
            ReplaceDrawingFill(properties, color, _document, stroke);
        }
        MarkShapeChanged();
    }

    internal static void ReplaceDrawingFill(OfficeXmlNode parent, OfficeColor color, WordDocument document, bool stroke) {
        OfficeXmlNode selected = parent.CreateElement(WordXml.A, "solidFill");
        OfficeXmlNode colorNode;
        if (color.ThemeSlot is string slot) {
            colorNode = selected.Append(selected.CreateElement(WordXml.A, "schemeClr"));
            colorNode.SetAttribute("val", slot);
        } else {
            OfficeColor resolved = color.Resolve(document.EffectiveCreationTheme);
            colorNode = selected.Append(selected.CreateElement(WordXml.A, "srgbClr"));
            colorNode.SetAttribute("val", resolved.ToRgbHex());
            if (resolved.A < 255) {
                OfficeXmlNode alpha = colorNode.Append(colorNode.CreateElement(WordXml.A, "alpha"));
                alpha.SetInt32Attribute("val", (int)Math.Round(resolved.A * 100000D / 255D));
            }
        }

        foreach (OfficeXmlNode fill in parent.Elements().Where(child => child.NamespaceId == WordXml.A &&
                DrawingFillChoices.Contains(child.LocalName)).ToList()) fill.Remove();
        if (!stroke) parent.InsertOrdered(selected, ShapePropertiesOrder);
        else parent.InsertBefore(selected, parent.FirstChild);
    }

    private static string NormalizeHexNoHash(string value) => value.Trim().TrimStart('#').ToUpperInvariant();

    private OfficeColor ResolveShapeColor(OfficeColor color) =>
        color.IsThemeRole ? OfficeXmlThemeColors.ResolveSchemeColor(ReadShapeColorScheme(), color.ThemeSlot) ??
            color.Resolve(_document.EffectiveCreationTheme) : color;

    private OfficeXmlNode ReadShapeColorScheme() {
        OfficeXmlNode retained = _document.RetainedColorSchemeNode;
        if (!retained.IsNone) return retained;
        const string relationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "theme";
        OfficeXmlNode theme = WordPackageView.For(_document).Main?.FirstPart(relationship)?.RootNamed(WordXml.A, "theme") ?? default;
        return theme.Child(WordXml.A, "themeElements").Child(WordXml.A, "clrScheme");
    }
}
