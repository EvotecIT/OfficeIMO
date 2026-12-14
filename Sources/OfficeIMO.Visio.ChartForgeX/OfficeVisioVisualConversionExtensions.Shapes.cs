using global::ChartForgeX.Topology;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;
using OfficeIMO.Drawing;
using global::ChartForgeX.Typography;

using OfficeIMO.ChartForgeX;

namespace OfficeIMO.Visio.ChartForgeX;

public static partial class OfficeVisioVisualConversionExtensions {
    private static void ApplyAuthoredTopologyStyles(
        VisioPage page,
        VisualArtifactInterchangeEnvelope envelope,
        OfficeVisioVisualOptions options,
        bool preserve,
        OfficeVisioVisualConversionReport report) {
        var edges = envelope.Edges.ToDictionary(edge => edge.Id.Trim(), StringComparer.Ordinal);
        foreach (var connector in page.Connectors) {
            if (!edges.TryGetValue(connector.Id, out var edge)) continue;
            if (edge.Topology!.Opacity == 0) {
                connector.LinePattern = 0;
                connector.BeginArrow = connector.EndArrow = EndArrow.None;
                connector.Label = string.Empty;
                continue;
            }
            if (edge.Topology.StrokeWidth is double width && width > 0) {
                connector.LineWeight = width / options.PixelsPerInch;
            }
            if (!string.IsNullOrEmpty(connector.Label)) {
                connector.TextStyle = CaptionStyle(connector.TextStyle, edge.Topology.TextStyle, edge.LabelColor,
                    "Edge", edge.Id, options, report);
                var font = edge.Topology.TextStyle;
                if ((!preserve || !edge.ResolvedLabelBounds.HasValue) && font != null &&
                    (font.FontSize.HasValue || font.FontFamily != null || font.FontWeight.HasValue || font.Italic)) {
                    connector.ResizeLabelToText(maximumWidth: 1.5D);
                }
            }
        }

        var nativeShapes = page.Shapes.ToDictionary(shape => shape.Id, StringComparer.Ordinal);
        foreach (var node in envelope.Nodes) {
            var topology = node.Topology!;
            var contour = topology.Shape;
            bool anchor = topology.Opacity == 0 && !topology.ShowLabel && string.IsNullOrEmpty(node.Label) && string.IsNullOrEmpty(node.Subtitle);
            if (!anchor && topology.ShowLabel) {
                var target = nativeShapes[node.Id.Trim()];
                ApplyCaptionAlignment(target, node);
                target.TextStyle = CaptionStyle(target.TextStyle, topology.TextStyle, node.LabelColor,
                    "Node", node.Id, options, report);
            }
            if (!anchor && topology.SurfacePaths.Count > 0 && node.Width > 0 && node.Height > 0) {
                ApplySurface(nativeShapes[node.Id.Trim()], node, report);
                continue;
            }
            if (contour == TopologyNodeShape.TextBlock) {
                var text = nativeShapes[node.Id.Trim()];
                text.LinePattern = text.FillPattern = 0;
                continue;
            }
            if (!anchor && contour == null && topology.CornerRadius.GetValueOrDefault() <= 0D) continue;
            var shape = nativeShapes[node.Id.Trim()];
            // Free connector tips can be glued to transparent topology nodes.
            // Keep the connection point without drawing a box or a generated ID.
            if (anchor) {
                shape.Text = string.Empty;
                shape.FillPattern = 0;
                shape.LinePattern = 0;
            }
            if (contour == null && topology.CornerRadius.GetValueOrDefault() <= 0D) continue;

            // Only replace the native contour, retaining the graph kind's styling, text and connection points.
            string? name = contour switch {
                TopologyNodeShape.Rectangle or TopologyNodeShape.Rounded => "Rectangle",
                TopologyNodeShape.Circle => "Circle",
                TopologyNodeShape.Ellipse => "Ellipse",
                TopologyNodeShape.Diamond => "Diamond",
                _ => null
            };
            if (name != null) shape.NameU = name;

            string? source = contour switch {
                TopologyNodeShape.Rounded when topology.CornerRadius.GetValueOrDefault(1D) > 0D => "rounded corners",
                null or TopologyNodeShape.Rectangle when topology.CornerRadius.GetValueOrDefault() > 0D => "rounded corners",
                TopologyNodeShape.Circle when Math.Abs(shape.Width.ToInches() - shape.Height.ToInches()) > 0.000001D => "circular contour in non-square bounds",
                _ when name == null => $"'{contour}' contour",
                _ => null
            };
            if (source == null) continue;
            report.Warn(OfficeVisioVisualDiagnosticCode.NodeShapeNormalized, OfficeVisioVisualEntityKind.Node, node.Id, "nodeShape",
                $"Node '{node.Id}' {source} could not be reproduced by the native '{shape.MasterNameU}' shape. The authored contour remains in the CFX envelope.");
        }
    }

    private static VisioTextStyle? CaptionStyle(VisioTextStyle? existing,
        TextStyleOverride? source, string? labelColor, string kind, string id,
        OfficeVisioVisualOptions options, OfficeVisioVisualConversionReport report) {
        var ink = MapNativeColor(source?.Color?.ToHexRgba() ?? labelColor, kind, id, report);
        if (ink == null && source?.HasOverrides != true) return existing;
        var style = existing ?? new VisioTextStyle();
        if (ink.HasValue) style.Color = ink.Value;
        if (source == null) return style;
        if (source.FontSize is double pixels) style.FontSize = OfficeLength.Points(pixels / options.PixelsPerInch * 72);
        if (source.FontWeight is int weight) style.Bold = weight >= 600;
        if (!string.IsNullOrWhiteSpace(source.FontFamily)) {
            var family = source.FontFamily!.Trim();
            var quoted = family[0] is '\'' or '"';
            var end = quoted ? family.IndexOf(family[0], 1) : family.IndexOf(',');
            var first = end < 0 ? family : quoted ? family.Substring(1, end - 1) : family.Substring(0, end);
            if (!string.IsNullOrWhiteSpace(first)) style.FontFamily = first.Trim();
        }
        if (source.Italic || style.Italic == true) {
            var fallback = new TextStyle();
            fallback.Font.Italic = style.Italic == true;
            style.Italic = source.Resolve(fallback).Font.Italic;
        }
        if (source.UnderlineStyle is { } underline) style.UnderlineStyle = Decoration(underline, "underline");
        if (source.StrikethroughStyle is { } strike) style.StrikethroughStyle = Decoration(strike, "strikethrough");
        return style;

        OfficeTextDecorationStyle Decoration(TextDecorationStyle decoration, string feature) {
            switch (decoration) {
                case TextDecorationStyle.None: return OfficeTextDecorationStyle.None;
                case TextDecorationStyle.Single: return OfficeTextDecorationStyle.Single;
                case TextDecorationStyle.Double: return OfficeTextDecorationStyle.Double;
                default:
                    report.Warn(OfficeVisioVisualDiagnosticCode.PresentationNotProjected, ParseEntityKind(kind), id, feature,
                        $"{kind} '{id}' uses a single line in Visio for its {decoration} {feature}.");
                    return OfficeTextDecorationStyle.Single;
            }
        }
    }

    private static void ApplyCaptionAlignment(VisioShape shape, VisualArtifactInterchangeNode node) {
        // Source extensions are also readable with the published ChartForgeX 5.0.0 model.
        if (!node.Extensions.TryGetValue("drawio.align", out var align))
            node.Extensions.TryGetValue("mermaid.captionAlignment", out align);
        node.Extensions.TryGetValue("drawio.verticalAlign", out var vertical);
        OfficeAlignment? horizontal = align switch {
            "left" => OfficeAlignment.Left,
            "center" => OfficeAlignment.Center,
            "right" => OfficeAlignment.Right,
            _ => null
        };
        OfficeTextVerticalAlignment? position = vertical switch {
            "top" => OfficeTextVerticalAlignment.Top,
            "middle" => OfficeTextVerticalAlignment.Center,
            "bottom" => OfficeTextVerticalAlignment.Bottom,
            _ => null
        };
        if (horizontal == null && position == null) return;
        shape.TextStyle ??= new VisioTextStyle();
        if (horizontal.HasValue) shape.TextStyle.HorizontalAlignment = horizontal;
        if (position.HasValue) shape.TextStyle.VerticalAlignment = position;
    }
}
