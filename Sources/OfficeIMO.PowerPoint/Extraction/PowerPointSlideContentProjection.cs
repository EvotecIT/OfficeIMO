using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

/// <summary>
/// Describes the text boxes, tables, charts and SmartArt of a loaded slide with the content records <see cref="PowerPointSlideReader"/>
/// returns, so extraction renders a loaded presentation and a streamed one through the same code. The records are read
/// straight from the slide's elements and carry only what extraction reads: other shapes are skipped, and identity,
/// visibility and image fields are left empty because the shape enumeration has already applied visibility.
/// </summary>
internal static class PowerPointSlideContentProjection {
    private const int Drawing = OfficeXmlNamespaces.DrawingML;

    internal static IEnumerable<PowerPointShapeContent> ProjectShapes(PowerPointSlide slide, bool includeHidden, PowerPointListMarkers markers) {
        foreach (PowerPointShape shape in slide.EnumerateShownShapes(includeHidden, drawnCharts: false)) {
            if (shape is PowerPointTextBox textBox) {
                yield return new PowerPointShapeContent(PowerPointShapeContentType.TextBox, null, null, null, false,
                    isVisible: true, depth: 0, textBox.ShapePlaceholderType, ProjectParagraphs(textBox, markers), null, null);
            } else if (shape is PowerPointTable table) {
                yield return new PowerPointShapeContent(PowerPointShapeContentType.Table, null, null, null, false,
                    isVisible: true, depth: 0, null, Array.Empty<PowerPointParagraphContent>(), ProjectTable(table, slide.PartRef), null);
            } else if (shape is PowerPointChart or PowerPointSmartArt) {
                yield return new PowerPointShapeContent(shape.ShapeContentType, null, shape.Name, null, false,
                    isVisible: true, depth: 0, null, Array.Empty<PowerPointParagraphContent>(), null, null, () => PowerPointGraphicText.Read(shape));
            }
        }
    }

    /// <summary>Projects a loaded text box's paragraphs, as <see cref="PowerPointTextBox.Paragraphs"/> lists them.</summary>
    internal static IReadOnlyList<PowerPointParagraphContent> ProjectParagraphs(PowerPointTextBox textBox, PowerPointListMarkers markers) {
        PowerPointPartRef slidePart = textBox.OwnerSlide?.PartRef ?? default;
        OfficeXmlNode body = textBox.BodyElement;
        PowerPointInheritedListMarkers inherited = markers.For(slidePart);
        PowerPointPlaceholderKey placeholder = PowerPointPlaceholderKey.Of(textBox.PlaceholderElement);
        OfficeXmlNode listStyle = textBox.TextListStyleElement;
        return ProjectParagraphs(body, slidePart, level => inherited.Resolve(placeholder, listStyle, level));
    }

    internal static PowerPointTableContent ProjectTable(PowerPointTable table, PowerPointPartRef slidePart) {
        OfficeXmlNode element = table.TableNode;
        OfficeXmlNode grid = element.Child(Drawing, "tblGrid");
        var rows = new List<PowerPointTableRowContent>();
        foreach (OfficeXmlNode row in element.Children(Drawing, "tr")) {
            var cells = new List<PowerPointTableCellContent>();
            foreach (OfficeXmlNode cell in row.Children(Drawing, "tc")) {
                cells.Add(new PowerPointTableCellContent(ProjectParagraphs(cell.Child(Drawing, "txBody"), slidePart)) {
                    RowSpan = cell.Int32Attribute("rowSpan") ?? 1,
                    ColumnSpan = cell.Int32Attribute("gridSpan") ?? 1
                });
            }
            rows.Add(new PowerPointTableRowContent(cells));
        }
        return new PowerPointTableContent(null, grid.Children(Drawing, "gridCol").Count,
            element.Child(Drawing, "tblPr").BooleanAttribute("firstRow") == true, rows, hasGrid: grid.Exists);
    }

    private static IReadOnlyList<PowerPointParagraphContent> ProjectParagraphs(OfficeXmlNode body, PowerPointPartRef slidePart,
        Func<int, PowerPointEffectiveParagraphStyle?>? inherited = null) {
        List<PowerPointParagraphContent>? paragraphs = null;
        foreach (OfficeXmlNode paragraph in body.Children(Drawing, "p")) {
            (paragraphs ??= new List<PowerPointParagraphContent>()).Add(ProjectParagraph(paragraph, slidePart, inherited));
        }
        return paragraphs ?? (IReadOnlyList<PowerPointParagraphContent>)Array.Empty<PowerPointParagraphContent>();
    }

    // Reads what PowerPointParagraph and PowerPointTextRun report for a slide paragraph without creating them.
    private static PowerPointParagraphContent ProjectParagraph(OfficeXmlNode paragraph, PowerPointPartRef slidePart,
        Func<int, PowerPointEffectiveParagraphStyle?>? inherited) {
        var inlines = new List<PowerPointInlineContent>();
        foreach (OfficeXmlNode child in paragraph.Children()) {
            if (PowerPointEquationText.IsEquation(child)) {
                inlines.Add(new PowerPointInlineContent(PowerPointParagraphInlineKind.Run, PowerPointEquationText.Read(child), null, null));
            }
            if (child.NamespaceId != Drawing) continue;
            switch (child.LocalName) {
                case "r":
                    OfficeXmlNode click = child.Child(Drawing, "rPr").Child(Drawing, "hlinkClick");
                    Uri? hyperlink = PowerPointHyperlinkResolver.Resolve(slidePart, slidePart, click);
                    inlines.Add(new PowerPointInlineContent(PowerPointParagraphInlineKind.Run,
                        child.ChildText(Drawing, "t") ?? string.Empty, hyperlink, null));
                    break;
                case "br":
                    inlines.Add(PowerPointInlineContent.LineBreak);
                    break;
                case "fld":
                    string? text = child.ChildText(Drawing, "t");
                    inlines.Add(new PowerPointInlineContent(PowerPointParagraphInlineKind.Field, text ?? string.Empty,
                        null, text == null ? child.InnerText : null));
                    break;
            }
        }
        OfficeXmlNode properties = paragraph.Child(Drawing, "pPr");
        OfficeXmlNode numbering = properties.Child(Drawing, "buAutoNum");
        bool pictureBullet = properties.Child(Drawing, "buBlip").Exists;
        return PowerPointParagraphContent.Create(inlines, properties.Int32Attribute("lvl"),
            properties.Child(Drawing, "buChar").Attribute("char") ?? (pictureBullet ? PowerPointParagraphContent.PictureBullet : null), numbering.Exists,
            PowerPointSlideReader.ParseNumberingScheme(numbering.Attribute("type")), numbering.Int32Attribute("startAt"),
            pictureBullet || numbering.Exists || properties.Child(Drawing, "buChar").Exists || properties.Child(Drawing, "buNone").Exists ? null : inherited);
    }
}
