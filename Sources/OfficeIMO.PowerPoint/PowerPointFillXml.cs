using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>Reads and writes the DrawingML fill choices (<c>a:noFill</c> to <c>a:grpFill</c>) shapes and table cells share.</summary>
    internal static class PowerPointFillXml {
        private const int D = OfficeXmlNamespaces.DrawingML;

        internal static readonly string[] FillChoiceNames = { "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill" };

        /// <summary>The local fill among the children of <paramref name="properties"/>, or null when it inherits one.</summary>
        internal static PowerPointFill? Read(OfficeXmlNode properties, PowerPointPartRef part) {
            if (properties.IsNone) return null;
            for (OfficeXmlNode child = properties.FirstChild; !child.IsNone; child = child.NextSibling) {
                if (child.NamespaceId != D) continue;
                PowerPointFill? fill;
                switch (child.LocalName) {
                    case "noFill": return PowerPointFill.NoFill;
                    case "grpFill": return PowerPointFill.GroupFill;
                    case "solidFill":
                        fill = PowerPointDrawingColor.Read(child) is { } color ? new PowerPointSolidFill(color) : null;
                        break;
                    case "gradFill": fill = ReadGradient(child); break;
                    case "pattFill": fill = ReadPattern(child); break;
                    case "blipFill": fill = ReadPicture(child, part); break;
                    default: continue;
                }
                // A local fill the model can't describe is still a local fill: it reads as unsupported, not as
                // inherited, so assigning it back keeps it.
                return fill ?? Preserve(child, part);
            }
            return null;
        }

        private static PowerPointFill Preserve(OfficeXmlNode fill, PowerPointPartRef part) {
            byte[]? image = null;
            string? contentType = null;
            if (fill.Child(D, "blip").Attribute(OfficeXmlNamespaces.Relationships, "embed") is { } id
                && part.TryGetRelationship(id, out PowerPointRelationship relationship) && !relationship.TargetPart.IsNone) {
                image = relationship.TargetPart.ReadBytes();
                contentType = relationship.TargetPart.ContentType ?? "application/octet-stream";
            }
            return new PowerPointFill.PowerPointPreservedFill(fill.Clone(preserveMarkup: true), part, image, contentType);
        }

        /// <summary>
        /// Replaces the fill choice among the children of <paramref name="properties"/> with <paramref name="fill"/>, in
        /// schema order; a null fill removes the local fill. A replaced picture's image goes when nothing else uses it.
        /// </summary>
        internal static void Write(OfficeXmlNode properties, PowerPointFill? fill, PowerPointPartRef part, Func<OfficeColor, OfficeTheme?> theme,
            OfficeXmlChildOrder order) {
            string? previousImage = properties.Child(D, "blipFill").Child(D, "blip").Attribute(OfficeXmlNamespaces.Relationships, "embed");
            OfficeXmlNode created = fill == null ? default : Create(properties, fill, part, theme);
            foreach (string name in FillChoiceNames) properties.RemoveChildren(D, name);
            if (!created.IsNone) properties.InsertOrdered(created, order);
            if (previousImage != null) part.RemoveRelationshipIfUnused(previousImage, default);
            part.MarkEdited();
        }

        private static OfficeXmlNode Create(OfficeXmlNode context, PowerPointFill fill, PowerPointPartRef part, Func<OfficeColor, OfficeTheme?> theme) {
            switch (fill) {
                case PowerPointFill.PowerPointPreservedFill preserved:
                    return RestorePreserved(preserved, part);
                case PowerPointSolidFill solid:
                    return PowerPointDrawingColor.CreateFill(context, solid.Color, theme(solid.Color));
                case PowerPointGradientFill gradient:
                    return CreateGradient(context, gradient, theme);
                case PowerPointPatternFill pattern: {
                    OfficeXmlNode element = context.CreateElement(D, "pattFill");
                    element.SetAttribute("prst", pattern.Pattern.ToOpenXmlToken());
                    PowerPointDrawingColor.Append(element.Append(element.CreateElement(D, "fgClr")), pattern.Foreground, theme(pattern.Foreground));
                    PowerPointDrawingColor.Append(element.Append(element.CreateElement(D, "bgClr")), pattern.Background, theme(pattern.Background));
                    return element;
                }
                case PowerPointPictureFill picture:
                    return CreatePicture(context, picture, part);
                default:
                    if (fill.Kind == PowerPointFillKind.None) return context.CreateElement(D, "noFill");
                    if (fill.Kind == PowerPointFillKind.Group) return context.CreateElement(D, "grpFill");
                    throw new NotSupportedException("The fill kind " + fill.Kind + " can't be written.");
            }
        }

        // An unsupported fill's colours and relationships belong to the part, in the presentation, it was read from. Its
        // picture is added again when the fill's image was removed in the meantime.
        private static OfficeXmlNode RestorePreserved(PowerPointFill.PowerPointPreservedFill preserved, PowerPointPartRef part) {
            if (!preserved.Part.Equals(part)) {
                throw new NotSupportedException("An unsupported fill can only be assigned back within the slide, layout or master it was read from.");
            }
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

        private static OfficeXmlNode CreateGradient(OfficeXmlNode context, PowerPointGradientFill gradient, Func<OfficeColor, OfficeTheme?> theme) {
            OfficeXmlNode element = context.CreateElement(D, "gradFill");
            element.SetBooleanAttribute("rotWithShape", gradient.RotateWithShape);
            OfficeXmlNode stops = element.Append(element.CreateElement(D, "gsLst"));
            foreach (PowerPointGradientStop stop in gradient.Stops) {
                OfficeXmlNode gs = stops.Append(stops.CreateElement(D, "gs"));
                gs.SetInt32Attribute("pos", (int)Math.Round(stop.Position * 100000D));
                PowerPointDrawingColor.Append(gs, stop.Color, theme(stop.Color));
            }
            // A gradient read from the presentation keeps its scaling, focus and tile rectangle while its type stays.
            OfficeXmlNode source = gradient.Source;
            if (gradient.Type == PowerPointGradientType.Linear) {
                OfficeXmlNode linear = element.Append(element.CreateElement(D, "lin"));
                linear.SetInt32Attribute("ang", (int)Math.Round(gradient.Angle * 60000D) % 21600000);
                linear.SetBooleanAttribute("scaled", source.Child(D, "lin").BooleanAttribute("scaled") ?? false);
            } else if (source.Child(D, "path") is { Exists: true } sourcePath && ReadGradientType(sourcePath) == gradient.Type) {
                element.Append(sourcePath.Clone(preserveMarkup: true));
            } else {
                OfficeXmlNode path = element.Append(element.CreateElement(D, "path"));
                path.SetAttribute("path", gradient.Type switch {
                    PowerPointGradientType.Circle => "circle",
                    PowerPointGradientType.Rectangle => "rect",
                    _ => "shape"
                });
                OfficeXmlNode focus = path.Append(path.CreateElement(D, "fillToRect"));
                foreach (string side in new[] { "l", "t", "r", "b" }) focus.SetInt32Attribute(side, 50000);
            }
            if (source.Child(D, "tileRect") is { Exists: true } tile) element.Append(tile.Clone(preserveMarkup: true));
            return element;
        }

        private static OfficeXmlNode CreatePicture(OfficeXmlNode context, PowerPointPictureFill picture, PowerPointPartRef part) {
            if (double.IsNaN(picture.Transparency) || picture.Transparency < 0D || picture.Transparency > 1D) {
                throw new ArgumentOutOfRangeException(nameof(picture), "Picture transparency is between 0 and 1.");
            }
            if (part.Document is not { CanEditPackage: true } document) throw new InvalidOperationException("The part can't be edited.");
            string extension = picture.Format is { } format ? PowerPointImageContentTypes.GetExtension(format) : ExtensionFor(picture.ContentType);
            if (!document.TryAddPackageImagePart(part.Name, picture.ImageBytesNoCopy, picture.ContentType, extension, out string id, out _, out _,
                    reuse: true, rootedTarget: false)) {
                throw new InvalidOperationException("The picture fill image could not be added.");
            }
            OfficeXmlNode element = context.CreateElement(D, "blipFill");
            // A picture read from the presentation keeps whether it turns with the shape; a new one turns with it.
            element.SetBooleanAttribute("rotWithShape", picture.Source.BooleanAttribute("rotWithShape") ?? true);
            // So does the resolution its tiles are sized by, when it sets one.
            if (picture.Source.Attribute("dpi") is { } dpi) element.SetAttribute("dpi", dpi);
            OfficeXmlNode blip = element.Append(element.CreateElement(D, "blip"));
            blip.SetAttribute(OfficeXmlNamespaces.Relationships, "embed", id);
            if (picture.Transparency > 0D) {
                blip.Append(blip.CreateElement(D, "alphaModFix")).SetInt32Attribute("amt", (int)Math.Round((1D - picture.Transparency) * 100000D));
            }
            // A crop and the placement of a picture read from the presentation stay when only its transparency changes.
            OfficeXmlNode source = picture.Source;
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

        private static string ExtensionFor(string contentType) {
            int slash = contentType.IndexOf('/');
            string subtype = slash < 0 ? "bin" : contentType.Substring(slash + 1);
            int plus = subtype.IndexOf('+');
            if (plus >= 0) subtype = subtype.Substring(0, plus);
            return subtype switch { "jpeg" => "jpeg", "x-emf" => "emf", "x-wmf" => "wmf", _ => subtype };
        }

        private static PowerPointFill? ReadGradient(OfficeXmlNode element) {
            var stops = new List<PowerPointGradientStop>();
            foreach (OfficeXmlNode gs in element.Child(D, "gsLst").Children(D, "gs")) {
                int position = OfficeDrawingColorTransforms.ParsePercentage(gs.Attribute("pos")) ?? 0;
                if (PowerPointDrawingColor.Read(gs) is not { } color) return null;
                stops.Add(new PowerPointGradientStop(Math.Max(0D, Math.Min(1D, position / 100000D)), color));
            }
            if (stops.Count < 2) return null;
            OfficeXmlNode path = element.Child(D, "path");
            PowerPointGradientType type = path.IsNone ? PowerPointGradientType.Linear : ReadGradientType(path);
            double angle = (element.Child(D, "lin").Int32Attribute("ang") ?? 0) / 60000D;
            return new PowerPointGradientFill(stops, type, angle, element.Clone(preserveMarkup: true)) {
                // DrawingML rotates a gradient with its shape unless it says otherwise.
                RotateWithShape = element.BooleanAttribute("rotWithShape") ?? true
            };
        }

        private static PowerPointGradientType ReadGradientType(OfficeXmlNode path) => path.Attribute("path") switch {
            "circle" => PowerPointGradientType.Circle,
            "rect" => PowerPointGradientType.Rectangle,
            _ => PowerPointGradientType.Shape
        };

        private static PowerPointFill? ReadPattern(OfficeXmlNode element) {
            string token = element.Attribute("prst") ?? "pct5";
            if (!PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out PowerPointPatternType pattern)) return null;
            // A missing colour takes the DrawingML default; one this model can't hold, such as a transformed theme colour,
            // makes the fill unreadable, as for gradients, so writing it back can't change its colours.
            if (!TryReadPatternColor(element.Child(D, "fgClr"), OfficeColor.Black, out OfficeColor foreground)
                || !TryReadPatternColor(element.Child(D, "bgClr"), OfficeColor.White, out OfficeColor background)) {
                return null;
            }
            return new PowerPointPatternFill(pattern, foreground, background);
        }

        private static bool TryReadPatternColor(OfficeXmlNode element, OfficeColor fallback, out OfficeColor color) {
            color = fallback;
            if (element.IsNone || element.FirstChild.IsNone) return true;
            if (PowerPointDrawingColor.Read(element) is not { } read) return false;
            color = read;
            return true;
        }

        private static PowerPointFill? ReadPicture(OfficeXmlNode element, PowerPointPartRef part) {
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
            int amount = OfficeDrawingColorTransforms.ParsePercentage(blip.Child(D, "alphaModFix").Attribute("amt")) ?? 100000;
            return new PowerPointPictureFill(bytes, contentType, !element.Child(D, "tile").IsNone,
                Math.Max(0D, Math.Min(1D, 1D - amount / 100000D)), element.Clone(preserveMarkup: true));
        }
    }
}
