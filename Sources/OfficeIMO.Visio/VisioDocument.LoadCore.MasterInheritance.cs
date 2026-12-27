using System.Xml.Linq;

namespace OfficeIMO.Visio;

[PowerForge.Fluent.Fluent]
public partial class VisioDocument {
    /// <summary>Whether none of the shapes stores a position or size of its own. Every one of them asks, so the answer is kept.</summary>
    private static bool FollowsGroupSize(XElement shapes, XNamespace ns) {
        if (shapes.Annotation<GroupSizeUse>() is not { } use) {
            use = new GroupSizeUse(!shapes.Elements(ns + "Shape").Elements(ns + "Cell")
                .Any(cell => (string?)cell.Attribute("N") is "PinX" or "PinY" or "Width" or "Height"));
            shapes.AddAnnotation(use);
        }
        return use.Follows;
    }

    private sealed class GroupSizeUse {
        internal GroupSizeUse(bool follows) => Follows = follows;
        internal bool Follows { get; }
    }

    private static void ApplyInheritedMasterProperties(VisioShape shape, XElement element, XNamespace ns, VisioShape source) {
        var cells = new HashSet<string>(element.Elements(ns + "Cell").Attributes("N").Select(attribute => attribute.Value), StringComparer.Ordinal);
        if (element.Element(ns + "XForm") is XElement xform)
            foreach (XElement cell in xform.Elements()) cells.Add(cell.Name.LocalName);
        // Visio stores every child position and size that a resized group changed, so what is missing beside those is unchanged.
        // A group whose children store none was resized without them, and they follow its size.
        bool follows = element.Parent is not { } siblings || FollowsGroupSize(siblings, ns);
        double scaleX = follows && shape.Parent?.MasterShape?.WidthInches > 0 ? shape.Parent.WidthInches / shape.Parent.MasterShape.WidthInches : 1;
        double scaleY = follows && shape.Parent?.MasterShape?.HeightInches > 0 ? shape.Parent.HeightInches / shape.Parent.MasterShape.HeightInches : 1;
        if (!shape.HasExplicitWidth) shape.WidthInches = source.WidthInches * scaleX;
        if (!shape.HasExplicitHeight) shape.HeightInches = source.HeightInches * scaleY;
        if (!shape.HasExplicitLocPinX) shape.LocPinXInches = source.LocPinXInches * scaleX;
        if (!shape.HasExplicitLocPinY) shape.LocPinYInches = source.LocPinYInches * scaleY;
        // Resolved zero pins are meaningful coordinates, not authoring defaults.
        shape.HasExplicitLocPinX = true; shape.HasExplicitLocPinY = true;
        if (!cells.Contains("PinX")) shape.PinXInches = source.PinXInches * scaleX;
        if (!cells.Contains("PinY")) shape.PinYInches = source.PinYInches * scaleY;
        if (!cells.Contains("Angle")) shape.Angle = source.Angle;
        if (string.IsNullOrEmpty(shape.NativeStyleReferences?.LineStyle)) {
            if (!cells.Contains("LineWeight")) shape.LoadLineWeight(source.LineWeight, source.IsHairline);
            if (!cells.Contains("LineColor")) shape.LineColor = source.LineColor;
            else if (!cells.Contains("LineColorTrans")) shape.LineColor = VisioNativePaintStyleResolver.InheritTransparency(shape.LineColor, source.LineColor);
            if (!cells.Contains("LinePattern")) shape.LinePattern = source.LinePattern;
        }
        if (string.IsNullOrEmpty(shape.NativeStyleReferences?.FillStyle)) {
            if (!cells.Contains("FillForegnd")) shape.FillColor = source.FillColor;
            else if (!cells.Contains("FillForegndTrans")) shape.FillColor = VisioNativePaintStyleResolver.InheritTransparency(shape.FillColor, source.FillColor);
            if (!cells.Contains("FillPattern")) shape.FillPattern = source.FillPattern;
        }
        VisioNativePaintStyleResolver.ApplyLocalTransparency(shape, element);
        shape.ThemeCells = VisioThemeResolver.Inherit(source.ThemeCells, shape.ThemeCells);
        InheritRowCells(shape, source);
        shape.Type ??= source.Type;
        if (element.Element(ns + "Text") == null) {
            shape.Text = source.Text;
            shape.PreservedTextValue = source.PreservedTextValue;
            // Inherited text is immutable during loading and projection. Share its XML
            // so a compact master cannot expand into a full tree for every instance.
            shape.PreservedTextElement = source.PreservedTextElement;
            shape.HasInheritedText = true;
        }
        if (source.TextStyle != null) {
            var style = source.TextStyle.Clone();
            // Visio marks the values it derived for this shape as inherited. Beside those, a missing one equals the master's.
            bool derived = element.Elements(ns + "Cell").Any(cell => (string?)cell.Attribute("F") == "Inh");
            if (!derived) style.ScaleTextBlock(source.WidthInches > 0 ? shape.WidthInches / source.WidthInches : 1, source.HeightInches > 0 ? shape.HeightInches / source.HeightInches : 1);
            bool preservedCharacter = shape.PreservedNonGeometrySections.Any(section => IsCharacterSection((string?)section.Attribute("N")));
            bool preservedParagraph = shape.PreservedNonGeometrySections.Any(section => IsParagraphSection((string?)section.Attribute("N")));
            bool explicitTextStyle = !string.IsNullOrEmpty(shape.NativeStyleReferences?.TextStyle);
            shape.TextStyle ??= new VisioTextStyle();
            shape.TextStyle.InheritUnsetFrom(style, inheritCharacter: !preservedCharacter && !explicitTextStyle,
                inheritParagraph: !preservedParagraph && !explicitTextStyle);
            if (!preservedCharacter && !explicitTextStyle)
                shape.CharacterSectionSource = CaptureInheritedTextSection(shape.CharacterSectionSource, source.CharacterSectionSource, shape.TextStyle, ns, character: true);
            if (!preservedParagraph && !explicitTextStyle)
                shape.ParagraphSectionSource = CaptureInheritedTextSection(shape.ParagraphSectionSource, source.ParagraphSectionSource, shape.TextStyle, ns, character: false);
        }
    }

    // Loading resolves inherited line and fill values from the master or style into the model.
    // Only the cells on the shape element are local; the others must not be saved as overrides.
    private static void MarkLocalLineAndFillCells(VisioShape shape, XElement element, XNamespace ns) {
        shape.HasExplicitLineWeight = false;
        shape.HasExplicitLinePattern = false;
        shape.HasExplicitLineColor = false;
        shape.HasExplicitFillPattern = false;
        shape.HasExplicitFillColor = false;
        foreach (XElement cell in element.Elements(ns + "Cell")) {
            switch ((string?)cell.Attribute("N")) {
                case "LineWeight":
                    shape.HasExplicitLineWeight = true;
                    break;
                case "LinePattern":
                    shape.HasExplicitLinePattern = true;
                    break;
                case "LineColor":
                    shape.HasExplicitLineColor = true;
                    break;
                case "FillPattern":
                    shape.HasExplicitFillPattern = true;
                    break;
                case "FillForegnd":
                    shape.HasExplicitFillColor = true;
                    break;
            }
        }
    }
}
