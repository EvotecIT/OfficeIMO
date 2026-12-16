using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Runtime.CompilerServices;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>Reads and writes the DrawingML fill choices (<c>a:noFill</c> to <c>a:grpFill</c>) shapes and table cells share.</summary>
    internal static class PowerPointFillXml {
        private const int D = OfficeXmlNamespaces.DrawingML;

        internal static readonly string[] FillChoiceNames = { "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill" };

        // A fill the model can only approximate, such as a colour transform or a picture effect, remembers the markup it
        // was read from, so assigning the same fill back within its part keeps that markup.
        private static readonly ConditionalWeakTable<OfficeShapeFill, PreservedFill> Preserved = new();

        private sealed class PreservedFill {
            internal PreservedFill(OfficeXmlNode source, PowerPointPartRef part, byte[]? image, string? imageContentType) {
                Source = source;
                Part = part;
                Image = image;
                ImageContentType = imageContentType;
            }

            internal OfficeXmlNode Source { get; }
            internal PowerPointPartRef Part { get; }
            internal byte[]? Image { get; }
            internal string? ImageContentType { get; }
        }

        /// <summary>
        /// The local fill among the children of <paramref name="properties"/>, or null when it inherits one, from its
        /// group as well as from its style.
        /// </summary>
        internal static OfficeShapeFill? Read(OfficeXmlNode properties, PowerPointPartRef part) {
            if (properties.IsNone) return null;
            for (OfficeXmlNode child = properties.FirstChild; !child.IsNone; child = child.NextSibling) {
                if (child.NamespaceId != D) continue;
                OfficeShapeFill? fill;
                switch (child.LocalName) {
                    case "noFill": return OfficeShapeFill.None;
                    case "grpFill": return null;
                    case "solidFill":
                        fill = PowerPointDrawingColor.Read(child) is { } color ? OfficeShapeFill.Solid(color) : null;
                        break;
                    case "gradFill": fill = ReadGradient(child); break;
                    case "pattFill": fill = ReadPattern(child); break;
                    case "blipFill": fill = ReadPicture(child, part); break;
                    default: continue;
                }
                // A local fill the model can't describe is still a local fill: it reads as its closest description, and
                // assigning it back keeps the markup.
                return fill ?? Preserve(child, part);
            }
            return null;
        }

        private static OfficeShapeFill Preserve(OfficeXmlNode fill, PowerPointPartRef part) {
            byte[]? image = null;
            string? contentType = null;
            if (fill.Child(D, "blip").Attribute(OfficeXmlNamespaces.Relationships, "embed") is { } id
                && part.TryGetRelationship(id, out PowerPointRelationship relationship) && !relationship.TargetPart.IsNone) {
                image = relationship.TargetPart.ReadBytes();
                contentType = relationship.TargetPart.ContentType ?? "application/octet-stream";
            }
            OfficeShapeFill approximation = Approximate(fill, image, contentType);
            Preserved.Add(approximation, new PreservedFill(fill.Clone(preserveMarkup: true), part, image, contentType));
            return approximation;
        }

        // The closest description of a fill whose details the model can't hold: its kind, with the base colours it names.
        private static OfficeShapeFill Approximate(OfficeXmlNode fill, byte[]? image, string? contentType) {
            switch (fill.LocalName) {
                case "gradFill": {
                    var stops = new List<OfficeGradientStop>();
                    foreach (OfficeXmlNode gs in fill.Child(D, "gsLst").Children(D, "gs")) {
                        int position = OfficeDrawingColorTransforms.ParsePercentage(gs.Attribute("pos")) ?? 0;
                        stops.Add(new OfficeGradientStop(Math.Max(0D, Math.Min(1D, position / 100000D)), BaseColor(gs, OfficeColor.Black)));
                    }
                    if (stops.Count < 2) stops = new List<OfficeGradientStop> { new(0D, OfficeColor.Black), new(1D, OfficeColor.White) };
                    OfficeXmlNode path = fill.Child(D, "path");
                    bool rotate = fill.BooleanAttribute("rotWithShape") ?? true;
                    return path.IsNone
                        ? OfficeShapeFill.LinearGradient((fill.Child(D, "lin").Int32Attribute("ang") ?? 0) / 60000D, stops, rotate)
                        : OfficeShapeFill.PathGradient(ReadGradientPath(path), stops, rotate);
                }
                case "pattFill":
                    if (!PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(fill.Attribute("prst") ?? "pct5", out OfficePresetPatternType pattern)) {
                        pattern = OfficePresetPatternType.Percent5;
                    }
                    return OfficeShapeFill.Patterned(pattern, BaseColor(fill.Child(D, "fgClr"), OfficeColor.Black),
                        BaseColor(fill.Child(D, "bgClr"), OfficeColor.White));
                case "blipFill" when image is { Length: > 0 }:
                    return OfficeShapeFill.PictureFromDocument(image, contentType, !fill.Child(D, "tile").IsNone);
                default:
                    return OfficeShapeFill.Solid(BaseColor(fill, OfficeColor.Black));
            }
        }

        // The colour a colour choice names before its transforms, or the fallback when it names none the model holds.
        private static OfficeColor BaseColor(OfficeXmlNode container, OfficeColor fallback) {
            for (OfficeXmlNode child = container.FirstChild; !child.IsNone; child = child.NextSibling) {
                if (child.NamespaceId != D) continue;
                string? value = child.LocalName switch {
                    "srgbClr" => child.Attribute("val"),
                    "sysClr" => child.Attribute("lastClr"),
                    _ => null
                };
                if (value != null && OfficeColor.TryParse(value, out OfficeColor color)) return color;
            }
            return PowerPointDrawingColor.Read(container) ?? fallback;
        }

        /// <summary>
        /// Replaces the fill choice among the children of <paramref name="properties"/> with <paramref name="fill"/>, in
        /// schema order; a null fill removes the local fill. A replaced picture's image goes when nothing else uses it.
        /// </summary>
        internal static void Write(OfficeXmlNode properties, OfficeShapeFill? fill, PowerPointPartRef part, Func<OfficeColor, OfficeTheme?> theme,
            OfficeXmlChildOrder order) {
            string? previousImage = properties.Child(D, "blipFill").Child(D, "blip").Attribute(OfficeXmlNamespaces.Relationships, "embed");
            OfficeXmlNode created = fill == null ? default : Create(properties, fill, part, theme);
            foreach (string name in FillChoiceNames) properties.RemoveChildren(D, name);
            if (!created.IsNone) properties.InsertOrdered(created, order);
            if (previousImage != null) part.RemoveRelationshipIfUnused(previousImage, default);
            part.MarkEdited();
        }

        private static OfficeXmlNode Create(OfficeXmlNode properties, OfficeShapeFill fill, PowerPointPartRef part, Func<OfficeColor, OfficeTheme?> theme) {
            if (Preserved.TryGetValue(fill, out PreservedFill? preserved) && preserved.Part.Equals(part)) {
                return RestorePreserved(preserved, part);
            }
            switch (fill.Kind) {
                case OfficeShapeFillKind.None:
                    return properties.CreateElement(D, "noFill");
                case OfficeShapeFillKind.Solid:
                    return PowerPointDrawingColor.CreateFill(properties, fill.Color, theme(fill.Color));
                case OfficeShapeFillKind.LinearGradient:
                case OfficeShapeFillKind.PathGradient:
                    return CreateGradient(properties, fill, theme);
                case OfficeShapeFillKind.Pattern: {
                    OfficeXmlNode element = properties.CreateElement(D, "pattFill");
                    element.SetAttribute("prst", fill.Pattern.ToOpenXmlToken());
                    PowerPointDrawingColor.Append(element.Append(element.CreateElement(D, "fgClr")), fill.Color, theme(fill.Color));
                    PowerPointDrawingColor.Append(element.Append(element.CreateElement(D, "bgClr")), fill.BackgroundColor, theme(fill.BackgroundColor));
                    return element;
                }
                case OfficeShapeFillKind.Picture:
                    return CreatePicture(properties, fill, part);
                default:
                    throw new NotSupportedException("The fill kind " + fill.Kind + " can't be written.");
            }
        }

        // An approximated fill's colours and relationships belong to the part it was read from. Its picture is added again
        // when the fill's image was removed in the meantime.
        private static OfficeXmlNode RestorePreserved(PreservedFill preserved, PowerPointPartRef part) {
            OfficeXmlNode element = preserved.Source.Clone(preserveMarkup: true);
            OfficeXmlNode blip = element.Child(D, "blip");
            if (preserved.Image is { } image && blip.Attribute(OfficeXmlNamespaces.Relationships, "embed") is { } id
                && !(part.TryGetRelationship(id, out PowerPointRelationship relationship) && !relationship.TargetPart.IsNone)) {
                if (part.Document is not { CanEditPackage: true } document) throw new InvalidOperationException("The part can't be edited.");
                string contentType = preserved.ImageContentType ?? "application/octet-stream";
                if (!document.TryAddPackageImagePart(part.Name, image, contentType, ExtensionFor(contentType), out string added, out _, out _,
                        reuse: true, rootedTarget: false)) {
                    throw new InvalidOperationException("The fill's picture could not be added again.");
                }
                blip.SetAttribute(OfficeXmlNamespaces.Relationships, "embed", added);
            }
            return element;
        }

        private static OfficeXmlNode CreateGradient(OfficeXmlNode properties, OfficeShapeFill gradient, Func<OfficeColor, OfficeTheme?> theme) {
            OfficeXmlNode element = properties.CreateElement(D, "gradFill");
            element.SetBooleanAttribute("rotWithShape", gradient.RotateWithShape);
            OfficeXmlNode stops = element.Append(element.CreateElement(D, "gsLst"));
            foreach (OfficeGradientStop stop in gradient.GradientStops) {
                OfficeXmlNode gs = stops.Append(stops.CreateElement(D, "gs"));
                gs.SetInt32Attribute("pos", (int)Math.Round(stop.Offset * 100000D));
                PowerPointDrawingColor.Append(gs, stop.Color, theme(stop.Color));
            }
            // A gradient replacing one of the same type keeps its scaling, focus and tile rectangle.
            OfficeXmlNode source = properties.Child(D, "gradFill");
            if (gradient.Kind == OfficeShapeFillKind.LinearGradient) {
                OfficeXmlNode linear = element.Append(element.CreateElement(D, "lin"));
                linear.SetInt32Attribute("ang", (int)Math.Round(gradient.GradientAngleDegrees * 60000D) % 21600000);
                linear.SetBooleanAttribute("scaled", source.Child(D, "lin").BooleanAttribute("scaled") ?? false);
            } else if (source.Child(D, "path") is { Exists: true } sourcePath && ReadGradientPath(sourcePath) == gradient.GradientPath) {
                element.Append(sourcePath.Clone(preserveMarkup: true));
            } else {
                OfficeXmlNode path = element.Append(element.CreateElement(D, "path"));
                path.SetAttribute("path", gradient.GradientPath switch {
                    OfficeGradientPathShape.Circle => "circle",
                    OfficeGradientPathShape.Rectangle => "rect",
                    _ => "shape"
                });
                OfficeXmlNode focus = path.Append(path.CreateElement(D, "fillToRect"));
                foreach (string side in new[] { "l", "t", "r", "b" }) focus.SetInt32Attribute(side, 50000);
            }
            if (!source.IsNone && (source.Child(D, "path").IsNone == (gradient.Kind == OfficeShapeFillKind.LinearGradient))
                && source.Child(D, "tileRect") is { Exists: true } tile) {
                element.Append(tile.Clone(preserveMarkup: true));
            }
            return element;
        }

        private static OfficeXmlNode CreatePicture(OfficeXmlNode properties, OfficeShapeFill picture, PowerPointPartRef part) {
            byte[] image = picture.ImageBytes ?? throw new ArgumentException("A picture fill needs an image.", nameof(picture));
            if (part.Document is not { CanEditPackage: true } document) throw new InvalidOperationException("The part can't be edited.");
            string contentType = picture.ImageContentType
                ?? (OfficeImageReader.TryIdentifyByContent(image, null, out OfficeImageInfo info) ? info.ContentType : "application/octet-stream");
            // A picture replacing the same image keeps its crop, resolution and placement, so changing only its
            // transparency or tiling changes nothing else.
            OfficeXmlNode source = properties.Child(D, "blipFill");
            if (!source.IsNone && !SameImage(source, part, image)) source = default;
            if (!document.TryAddPackageImagePart(part.Name, image, contentType, ExtensionFor(contentType), out string id, out _, out _,
                    reuse: true, rootedTarget: false)) {
                throw new InvalidOperationException("The picture fill image could not be added.");
            }
            OfficeXmlNode element = properties.CreateElement(D, "blipFill");
            element.SetBooleanAttribute("rotWithShape", source.BooleanAttribute("rotWithShape") ?? true);
            if (source.Attribute("dpi") is { } dpi) element.SetAttribute("dpi", dpi);
            OfficeXmlNode blip = element.Append(element.CreateElement(D, "blip"));
            blip.SetAttribute(OfficeXmlNamespaces.Relationships, "embed", id);
            if (picture.Opacity is { } opacity && opacity < 1D) {
                blip.Append(blip.CreateElement(D, "alphaModFix")).SetInt32Attribute("amt", (int)Math.Round(opacity * 100000D));
            }
            OfficeXmlNode crop = source.Child(D, "srcRect");
            if (crop.Exists) element.Append(crop.Clone());
            OfficeXmlNode placement = source.Child(D, picture.Tile ? "tile" : "stretch");
            if (placement.Exists) {
                element.Append(placement.Clone());
            } else if (picture.Tile) {
                OfficeXmlNode tile = element.Append(element.CreateElement(D, "tile"));
                tile.SetInt32Attribute("tx", 0);
                tile.SetInt32Attribute("ty", 0);
                tile.SetInt32Attribute("sx", 100000);
                tile.SetInt32Attribute("sy", 100000);
                tile.SetAttribute("flip", "none");
                tile.SetAttribute("algn", "tl");
            } else {
                element.Append(element.CreateElement(D, "stretch")).Append(element.CreateElement(D, "fillRect"));
            }
            return element;
        }

        private static bool SameImage(OfficeXmlNode blipFill, PowerPointPartRef part, byte[] image) {
            string? id = blipFill.Child(D, "blip").Attribute(OfficeXmlNamespaces.Relationships, "embed");
            if (id == null || !part.TryGetRelationship(id, out PowerPointRelationship relationship) || relationship.TargetPart.IsNone) return false;
            byte[] current = relationship.TargetPart.ReadBytes();
            return current.AsSpan().SequenceEqual(image);
        }

        private static string ExtensionFor(string contentType) {
            int slash = contentType.IndexOf('/');
            string subtype = slash < 0 ? "bin" : contentType.Substring(slash + 1);
            int plus = subtype.IndexOf('+');
            if (plus >= 0) subtype = subtype.Substring(0, plus);
            return subtype switch { "jpeg" => "jpeg", "x-emf" => "emf", "x-wmf" => "wmf", _ => subtype };
        }

        private static OfficeShapeFill? ReadGradient(OfficeXmlNode element) {
            var stops = new List<OfficeGradientStop>();
            foreach (OfficeXmlNode gs in element.Child(D, "gsLst").Children(D, "gs")) {
                int position = OfficeDrawingColorTransforms.ParsePercentage(gs.Attribute("pos")) ?? 0;
                if (PowerPointDrawingColor.Read(gs) is not { } color) return null;
                stops.Add(new OfficeGradientStop(Math.Max(0D, Math.Min(1D, position / 100000D)), color));
            }
            if (stops.Count < 2) return null;
            OfficeXmlNode path = element.Child(D, "path");
            // DrawingML rotates a gradient with its shape unless it says otherwise.
            bool rotate = element.BooleanAttribute("rotWithShape") ?? true;
            if (!path.IsNone) return OfficeShapeFill.PathGradient(ReadGradientPath(path), stops, rotate);
            double angle = (element.Child(D, "lin").Int32Attribute("ang") ?? 0) / 60000D;
            return OfficeShapeFill.LinearGradient(angle, stops, rotate);
        }

        private static OfficeGradientPathShape ReadGradientPath(OfficeXmlNode path) => path.Attribute("path") switch {
            "circle" => OfficeGradientPathShape.Circle,
            "rect" => OfficeGradientPathShape.Rectangle,
            _ => OfficeGradientPathShape.Shape
        };

        private static OfficeShapeFill? ReadPattern(OfficeXmlNode element) {
            string token = element.Attribute("prst") ?? "pct5";
            if (!PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out OfficePresetPatternType pattern)) return null;
            // A missing colour takes the DrawingML default; one this model can't hold, such as a transformed theme colour,
            // makes the fill approximate, as for gradients, so writing it back can't change its colours.
            if (!TryReadPatternColor(element.Child(D, "fgClr"), OfficeColor.Black, out OfficeColor foreground)
                || !TryReadPatternColor(element.Child(D, "bgClr"), OfficeColor.White, out OfficeColor background)) {
                return null;
            }
            return OfficeShapeFill.Patterned(pattern, foreground, background);
        }

        private static bool TryReadPatternColor(OfficeXmlNode element, OfficeColor fallback, out OfficeColor color) {
            color = fallback;
            if (element.IsNone || element.FirstChild.IsNone) return true;
            if (PowerPointDrawingColor.Read(element) is not { } read) return false;
            color = read;
            return true;
        }

        private static OfficeShapeFill? ReadPicture(OfficeXmlNode element, PowerPointPartRef part) {
            OfficeXmlNode blip = element.Child(D, "blip");
            string? id = blip.Attribute(OfficeXmlNamespaces.Relationships, "embed");
            if (id == null || !part.TryGetRelationship(id, out PowerPointRelationship relationship) || relationship.TargetPart.IsNone) return null;
            byte[] bytes = relationship.TargetPart.ReadBytes();
            string contentType = relationship.TargetPart.ContentType ?? "application/octet-stream";
            // Colour effects on the picture, such as greyscale or a duotone, and extensions, such as an SVG version of
            // the picture, are beyond this model; the fill is kept as it is.
            // One transparency is modelled; several compose, which a single value can't hold.
            int effects = 0;
            foreach (OfficeXmlNode effect in blip.Children()) {
                if (!effect.Is(D, "alphaModFix") || ++effects > 1) return null;
            }
            int? amount = OfficeDrawingColorTransforms.ParsePercentage(blip.Child(D, "alphaModFix").Attribute("amt"));
            double? opacity = amount is { } value ? Math.Max(0D, Math.Min(1D, value / 100000D)) : null;
            return OfficeShapeFill.PictureFromDocument(bytes, contentType, !element.Child(D, "tile").IsNone, opacity);
        }
    }
}
