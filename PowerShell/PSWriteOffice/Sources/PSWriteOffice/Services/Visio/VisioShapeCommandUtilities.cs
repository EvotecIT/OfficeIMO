using OfficeIMO.Drawing;
using OfficeIMO.Visio;

namespace PSWriteOffice.Services.Visio;

internal static class VisioShapeCommandUtilities
{
    internal static void ApplyShapeStyle(
        VisioShape shape,
        string? name,
        string? nameU,
        string? fillColor,
        string? lineColor,
        double? lineWeight,
        int? linePattern,
        int? fillPattern,
        double? angleDegrees)
    {
        if (!string.IsNullOrWhiteSpace(name))
        {
            shape.Name = name;
        }

        if (!string.IsNullOrWhiteSpace(nameU))
        {
            shape.NameU = nameU;
        }

        if (!string.IsNullOrWhiteSpace(fillColor))
        {
            shape.FillColor = OfficeColor.Parse(fillColor!);
        }

        if (!string.IsNullOrWhiteSpace(lineColor))
        {
            shape.LineColor = OfficeColor.Parse(lineColor!);
        }

        if (lineWeight.HasValue)
        {
            shape.LineWeight = lineWeight.Value;
        }

        if (linePattern.HasValue)
        {
            shape.LinePattern = linePattern.Value;
        }

        if (fillPattern.HasValue)
        {
            shape.FillPattern = fillPattern.Value;
        }

        if (angleDegrees.HasValue)
        {
            // The cmdlet angle turns counterclockwise; Rotation is clockwise.
            shape.Rotation = -angleDegrees.Value;
        }
    }

    internal static void ApplyConnectorStyle(
        VisioConnector connector,
        string? lineColor,
        double? lineWeight,
        int? linePattern,
        OfficeLineMarkerKind? beginArrow,
        OfficeLineMarkerKind? endArrow,
        string? label)
    {
        if (!string.IsNullOrWhiteSpace(lineColor))
        {
            connector.LineColor = OfficeColor.Parse(lineColor!);
        }

        if (lineWeight.HasValue)
        {
            connector.LineWeight = lineWeight.Value;
        }

        if (linePattern.HasValue)
        {
            connector.LinePattern = linePattern.Value;
        }

        if (beginArrow.HasValue)
        {
            connector.StartArrow = beginArrow.Value;
        }

        if (endArrow.HasValue)
        {
            connector.EndArrow = endArrow.Value;
        }

        if (!string.IsNullOrWhiteSpace(label))
        {
            connector.Label = label;
        }
    }
}
