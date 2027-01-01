using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint;

/// <summary>What a drawing of a shape or group holds.</summary>
internal enum PowerPointDrawnPart {
    /// <summary>Everything the shape shows.</summary>
    All,
    /// <summary>Everything but the text, which only shows its shadow and glow.</summary>
    AllButText,
    /// <summary>Only the shadow and glow, which lie below the shape.</summary>
    EffectsBelow,
    /// <summary>The shape with its soft edges and inner shadow, without what lies below it and without a line that soft edges do not fade.</summary>
    Body,
    /// <summary>Only the letters with an outline, without their shadow and glow.</summary>
    OutlinedLetters
}

// Drawings for formats that store a picture where they have no such object or effect.
internal static partial class PowerPointSlideImageRenderer {
    /// <summary>Draws the shapes its producer stored for a SmartArt diagram in a drawing of the size of its frame, not turned or mirrored, or returns null when there are none.</summary>
    internal static OfficeDrawing? CreateSmartArtDrawing(PowerPointSmartArt smartArt, int maximumImageBytes) {
        if (smartArt.OwnerSlide == null || !smartArt.TryCreateCachedDrawing(out PowerPointGroupShape shapes, out _)
            || !smartArt.TryGetExportBoundsPoints(out double left, out double top, out double width, out double height)
            || !(width > 0D && height > 0D)) return null;
        // The saved picture carries the turn of the frame.
        OfficeXmlNode transform = PowerPointGroupGeometry.FindTransform(shapes.XmlElement);
        foreach (string name in new[] { "rot", "flipH", "flipV" }) transform.RemoveAttribute(name);
        var drawing = new OfficeDrawing(width, height);
        AddSlideContent(new[] { shapes }, drawing, new List<OfficeDiagnostic>(), new PowerPointShapeBoundsMapping(-left, -top, 1D, 1D),
            GetSlideColorScheme(smartArt.OwnerSlide), new PowerPointImageExportOptions(), new PowerPointEmbeddedImageReadBudget(maximumImageBytes, maximumImageBytes), 0);
        return drawing.Elements.Count == 0 ? null : drawing;
    }

    /// <summary>
    /// Draws one part of a shape or group for a frame of the given size on the slide in points, or returns null when it can't be drawn. Effects
    /// below the shape are turned with it and can lie beyond the frame.
    /// </summary>
    internal static OfficeDrawing? CreatePartDrawing(PowerPointShape shape, double width, double height, PowerPointDrawnPart part, int maximumImageBytes) {
        var budget = new PowerPointEmbeddedImageReadBudget(maximumImageBytes, maximumImageBytes);
        PowerPointShapePaintContext context = CreatePaintContext(shape, 0D, 0D, new List<OfficeDiagnostic>(), budget.Read, default, budget.Recolor);
        try {
            if (shape is PowerPointGroupShape group) return CreateGroupEffectsDrawing(group, width, height, context,
                new PowerPointImageExportOptions { MaxGroupShapeDepth = LegacyPpt.Write.LegacyPptWriter.MaximumGroupNestingDepth }, budget, 0, part);
            if (shape is not PowerPointImage picture) {
                OfficeFontFaceCollection? fonts = shape is PowerPointTextBox ? ReadEmbeddedFonts(shape) : null;
                // The letters cast effects too when the fill lets them through.
                OfficeDrawing? Text() => shape is PowerPointTextBox box && !string.IsNullOrEmpty(ResolvePowerPointDisplayText(box))
                    ? CreateFittedTextBoxDrawing(box, width, height, context.Diagnostics, box.OwnerSlide == null ? default : GetSlideColorScheme(box.OwnerSlide),
                        OfficeDrawingTextLayout.CreateMetrics(fonts).MeasureText, null, default, context.ScaleX, context.ScaleY, context, fonts) : null;
                if (part == PowerPointDrawnPart.OutlinedLetters) {
                    context.DrawnLetters = part;
                    return Text();
                }
                OfficeDrawing? text = part == PowerPointDrawnPart.EffectsBelow ? Text() : null;
                OfficeDrawing? drawing = CreateShapeDrawing(shape, width, height, context, out _, text: text, drawn: part == PowerPointDrawnPart.AllButText ? PowerPointDrawnPart.All : part);
                if (part == PowerPointDrawnPart.Body || !(shape.FillForExport(out _, out _, out _) is var fill && (fill.IsNone || fill.Is(D, "noFill")))) return drawing;
                if (part != PowerPointDrawnPart.All) context.DrawnLetters = PowerPointDrawnPart.EffectsBelow;
                if (Text() is not { Elements.Count: > 0 } below) return drawing;
                return drawing == null ? below : new OfficeDrawing(width, height).AddDrawingForClippedRendering(drawing, 0D, 0D, null).AddDrawingForClippedRendering(below, 0D, 0D, null);
            }
            byte[] bytes = picture.GetImageBytes(budget.Read);
            if (bytes.Length == 0) return null;
            string? contentType = picture.ContentType;
            byte[] recolored = RecolorPicture(picture, bytes, context, () => ReadRasterFallback(picture, budget));
            if (!ReferenceEquals(recolored, bytes) && OfficeImageReader.TryIdentifyByContent(bytes = recolored, null, out OfficeImageInfo drawn)) contentType = drawn.ContentType;
            return CreatePictureDrawing(picture, bytes, contentType, new OfficeImagePlacement(0D, 0D, width, height), width, height, context, null, out _, drawn: part);
        } catch (Exception exception) when (exception is ArgumentException or OfficeLimitExceededException or InvalidOperationException or InvalidDataException) {
            return null;
        }
    }

    /// <summary>The fonts a presentation brings along, or null without any.</summary>
    private static OfficeFontFaceCollection? ReadEmbeddedFonts(PowerPointShape shape) {
        OfficeFontFaceCollection? fonts = null;
        foreach (PowerPointEmbeddedFont embedded in shape.OwnerPartRef.Document?.EmbeddedFonts ?? Array.Empty<PowerPointEmbeddedFont>()) {
            if (embedded.ToBytes() is not { } data) continue;
            OfficeFontStyle style = embedded.Style switch {
                PowerPointFontStyle.Bold => OfficeFontStyle.Bold, PowerPointFontStyle.Italic => OfficeFontStyle.Italic,
                PowerPointFontStyle.BoldItalic => OfficeFontStyle.Bold | OfficeFontStyle.Italic, _ => OfficeFontStyle.Regular
            };
            (fonts ??= new OfficeFontFaceCollection()).TryAdd(embedded.Typeface, data, OfficeFontFaceDescriptor.FromStyle(style));
        }
        return fonts;
    }
}
