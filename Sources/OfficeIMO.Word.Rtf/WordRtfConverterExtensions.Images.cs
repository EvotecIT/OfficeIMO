namespace OfficeIMO.Word.Rtf;

using OfficeIMO.Drawing;

public static partial class WordRtfConverterExtensions {
    private const double PixelsPerTwip = 96D / 1440D;
    private const double TwipsPerPixel = 1440D / 96D;

    private static bool TryCopyImageBlock(WordParagraph source, RtfDocument destination) {
        if (!string.IsNullOrEmpty(source.Text)) return false;
        return TryCopyImageBlocks(source, image => destination.AddImage(image.Data, options: new RtfImageOptions { Format = image.Format }));
    }

    private static bool TryCopyImageBlock(WordParagraph source, RtfSection destination) {
        if (!string.IsNullOrEmpty(source.Text)) return false;
        return TryCopyImageBlocks(source, image => destination.AddImage(image.Data, options: new RtfImageOptions { Format = image.Format }));
    }

    private static bool TryCopyImageBlocks(WordParagraph source, Func<RtfImage, RtfImage> addImage) {
        OfficeXmlNode sourceParagraph = source.Node();
        if (WordConverterNodes.HasMarkupInside(sourceParagraph) ||
            WordConverterNodes.ChildNodesIncludingMarkup(sourceParagraph).Any(child =>
                !child.IsModelElement() || (!child.IsW("pPr") && !child.IsW("r")))) {
            return false;
        }

        List<OfficeXmlNode> runs = sourceParagraph.ModelChildren("r").ToList();
        if (runs.Any(run => run.ModelChildren("footnoteReference").Any() ||
                            run.ModelChildren("endnoteReference").Any())) {
            return false;
        }
        if (runs.Any(run => !string.IsNullOrEmpty(
                source._document.RunView(sourceParagraph, run).Text))) {
            return false;
        }

        bool copied = false;
        foreach (OfficeXmlNode sourceRun in runs) {
            WordParagraph run = source._document.RunView(sourceParagraph, sourceRun);
            foreach (WordImage wordImage in run.EnumerateImages()) {
                RtfImage? image = CreateRtfImage(wordImage, out _, out _, out _);
                if (image == null) continue;
                CopyImage(image, addImage(image));
                copied = true;
            }
        }
        return copied;
    }

    private static RtfImage? CreateRtfImage(
        WordImage source,
        out OfficeImageFormat sourceFormat,
        out bool animationDiscarded,
        out bool hdrToneMapped) {
        sourceFormat = OfficeImageFormat.Unknown;
        animationDiscarded = false;
        hdrToneMapped = false;
        if (!source.HasContent) {
            return null;
        }

        byte[] bytes;
        try {
            bytes = source.ToBytes();
        } catch (InvalidOperationException) {
            return null;
        }

        if (bytes.Length == 0) {
            return null;
        }

        if (!TryCreateRtfImagePayload(
                bytes,
                source.FileName,
                out OfficeImageFormat format,
                out byte[] payload,
                out sourceFormat,
                out animationDiscarded,
                out hdrToneMapped)) {
            return null;
        }

        double visibleRatioX = 1d - ((source.CropLeftRatio is double cropRatio2 ? (int?)System.Math.Round(cropRatio2 * 100000D, System.MidpointRounding.AwayFromZero) : null) ?? 0) / 100000d - ((source.CropRightRatio is double cropRatio4 ? (int?)System.Math.Round(cropRatio4 * 100000D, System.MidpointRounding.AwayFromZero) : null) ?? 0) / 100000d;
        double visibleRatioY = 1d - ((source.CropTopRatio is double cropRatio6 ? (int?)System.Math.Round(cropRatio6 * 100000D, System.MidpointRounding.AwayFromZero) : null) ?? 0) / 100000d - ((source.CropBottomRatio is double cropRatio8 ? (int?)System.Math.Round(cropRatio8 * 100000D, System.MidpointRounding.AwayFromZero) : null) ?? 0) / 100000d;
        int? goalWidth = ToTwips((source.Width?.ToPixels()).HasValue && visibleRatioX > 0 ? (source.Width?.ToPixels()) / visibleRatioX : (source.Width?.ToPixels()));
        int? goalHeight = ToTwips((source.Height?.ToPixels()).HasValue && visibleRatioY > 0 ? (source.Height?.ToPixels()) / visibleRatioY : (source.Height?.ToPixels()));
        OfficeImageReader.TryValidateContent(payload, null, out OfficeImageInfo? info);
        var image = new RtfImage(format, payload) {
            SourceWidth = info?.Width > 0 ? info.Width : null,
            SourceHeight = info?.Height > 0 ? info.Height : null,
            DesiredWidthTwips = goalWidth,
            DesiredHeightTwips = goalHeight,
            CropLeftTwips = ToCropTwips((source.CropLeftRatio is double cropRatio16 ? (int?)System.Math.Round(cropRatio16 * 100000D, System.MidpointRounding.AwayFromZero) : null), goalWidth),
            CropRightTwips = ToCropTwips((source.CropRightRatio is double cropRatio18 ? (int?)System.Math.Round(cropRatio18 * 100000D, System.MidpointRounding.AwayFromZero) : null), goalWidth),
            CropTopTwips = ToCropTwips((source.CropTopRatio is double cropRatio20 ? (int?)System.Math.Round(cropRatio20 * 100000D, System.MidpointRounding.AwayFromZero) : null), goalHeight),
            CropBottomTwips = ToCropTwips((source.CropBottomRatio is double cropRatio22 ? (int?)System.Math.Round(cropRatio22 * 100000D, System.MidpointRounding.AwayFromZero) : null), goalHeight),
            AltText = source.AltText
        };
        return image;
    }

    private static void CopyImage(RtfImage source, RtfImage destination) {
        destination.SourceWidth = source.SourceWidth;
        destination.SourceHeight = source.SourceHeight;
        destination.DesiredWidthTwips = source.DesiredWidthTwips;
        destination.DesiredHeightTwips = source.DesiredHeightTwips;
        destination.ScaleXPercent = source.ScaleXPercent;
        destination.ScaleYPercent = source.ScaleYPercent;
        destination.CropLeftTwips = source.CropLeftTwips;
        destination.CropRightTwips = source.CropRightTwips;
        destination.CropTopTwips = source.CropTopTwips;
        destination.CropBottomTwips = source.CropBottomTwips;
        destination.AltText = source.AltText;
    }

    private static void AppendImage(WordDocument document, RtfImage image) {
        WordParagraph paragraph = document.AddParagraph();
        AppendImage(paragraph, image);
    }

    private static void AppendImage(WordSection section, RtfImage image) {
        WordParagraph paragraph = section.AddParagraph(newRun: true);
        AppendImage(paragraph, image);
    }

    private static void AppendImage(WordParagraph paragraph, RtfImage image) {
        if (!TryGetWordImagePayload(image, out byte[] payload, out string fileName)) {
            return;
        }

        using var stream = new MemoryStream(payload);
        if (!TryGetWordImageLayout(image, payload, fileName, out RtfImageLayout? layout)) return;
        OfficeLength? width = layout!.VisibleWidthTwips is { } widthTwips
            ? OfficeLength.Points(widthTwips / 20D) : null;
        OfficeLength? height = layout.VisibleHeightTwips is { } heightTwips
            ? OfficeLength.Points(heightTwips / 20D) : null;
        if (UsesOrdinaryRunningVmlImage(paragraph, image, layout)) {
            paragraph.AddImage(stream, width, height, new WordImageOptions { FileName = fileName, Vml = true, AltText = image.AltText ?? string.Empty });
            return;
        }
        WordImage output = paragraph.AddImage(stream, width, height, new WordImageOptions { FileName = fileName, AltText = image.AltText ?? string.Empty });
        output.CropLeftRatio = ((double?)(ToWordCrop(image.CropLeftTwips, layout.WidthTwips))) / 100000D;
        output.CropRightRatio = ((double?)(ToWordCrop(image.CropRightTwips, layout.WidthTwips))) / 100000D;
        output.CropTopRatio = ((double?)(ToWordCrop(image.CropTopTwips, layout.HeightTwips))) / 100000D;
        output.CropBottomRatio = ((double?)(ToWordCrop(image.CropBottomTwips, layout.HeightTwips))) / 100000D;
    }

    /// <summary>Retains the native RTF inline-picture carrier only in the qualified ordinary running-story profile.</summary>
    private static bool UsesOrdinaryRunningVmlImage(WordParagraph paragraph, RtfImage image, RtfImageLayout layout) {
        OfficeXmlNode node = paragraph.Node();
        if (node.IsNone ||
            !node.Ancestors().Any(story => story.IsW("hdr") || story.IsW("ftr")) ||
            node.Ancestors().Any(ancestor => ancestor.IsW("tc")) ||
            node.Ancestors().Any(ancestor => ancestor.IsW("txbxContent")) ||
            (image.CropLeftTwips ?? 0) != 0 || (image.CropRightTwips ?? 0) != 0 ||
            (image.CropTopTwips ?? 0) != 0 || (image.CropBottomTwips ?? 0) != 0) return false;
        return layout.VisibleWidthTwips is double width && width > 0D && !double.IsNaN(width) && !double.IsInfinity(width) &&
            layout.VisibleHeightTwips is double height && height > 0D && !double.IsNaN(height) && !double.IsInfinity(height);
    }

    private static int? ToCropTwips(int? fraction, int? goal) => fraction.HasValue && goal.HasValue ? checked((int)Math.Round(fraction.Value / 100000d * goal.Value, MidpointRounding.AwayFromZero)) : null;
    private static int? ToWordCrop(int? crop, double? goal) => crop.HasValue && goal > 0 ? checked((int)Math.Round(crop.Value / goal.Value * 100000d, MidpointRounding.AwayFromZero)) : null;

    private static bool CanWriteToWord(RtfImage image) =>
        TryGetWordImagePayload(image, out byte[] payload, out string fileName) && TryGetWordImageLayout(image, payload, fileName, out _);

    private static bool TryGetWordImageLayout(RtfImage image, byte[] payload, string fileName, out RtfImageLayout? layout) {
        OfficeImageReader.TryValidateContent(payload, fileName, out OfficeImageInfo? info);
        try {
            layout = image.ResolveLayoutTwips(info?.Width > 0 ? info.Width * 15d : null, info?.Height > 0 ? info.Height * 15d : null);
            return true;
        } catch (InvalidDataException) {
            layout = null;
            return false;
        }
    }

    private static bool TryCreateRtfImagePayload(
        byte[] bytes,
        string? fileName,
        out OfficeImageFormat format,
        out byte[] payload,
        out OfficeImageFormat sourceFormat,
        out bool animationDiscarded,
        out bool hdrToneMapped) {
        format = OfficeImageFormat.Unknown;
        payload = Array.Empty<byte>();
        sourceFormat = OfficeImageFormat.Unknown;
        animationDiscarded = false;
        hdrToneMapped = false;
        if (OfficeImageReader.TryValidateContent(bytes, fileName, out OfficeImageInfo info)) {
            sourceFormat = info.Format;
            switch (info.Format) {
                case OfficeImageFormat.Png:
                    format = OfficeImageFormat.Png;
                    payload = bytes;
                    return true;
                case OfficeImageFormat.Jpeg:
                    format = OfficeImageFormat.Jpeg;
                    payload = bytes;
                    return true;
                case OfficeImageFormat.Wmf:
                    format = OfficeImageFormat.Wmf;
                    payload = bytes;
                    return true;
                case OfficeImageFormat.Emf:
                    format = OfficeImageFormat.Emf;
                    payload = bytes;
                    return true;
                default:
                    if (OfficeImagePngConverter.TryConvertToPng(
                            bytes,
                            options: null,
                            out byte[] normalized,
                            out OfficeRasterDecodeInfo decodeInfo)) {
                        format = OfficeImageFormat.Png;
                        payload = normalized;
                        animationDiscarded = decodeInfo.AnimationDiscarded;
                        hdrToneMapped = decodeInfo.HdrToneMapped;
                        return true;
                    }
                    break;
            }
        }

        if (string.Equals(Path.GetExtension(fileName), ".dib", StringComparison.OrdinalIgnoreCase) &&
            OfficeImagePngConverter.TryConvertDibToPng(bytes, out byte[] dibPng)) {
            format = OfficeImageFormat.Png;
            payload = dibPng;
            return true;
        }
        return false;
    }

    private static bool TryGetWordImagePayload(RtfImage image, out byte[] payload, out string fileName) {
        payload = Array.Empty<byte>();
        fileName = string.Empty;
        if (image.Data.Length == 0) return false;

        if (image.Format == OfficeImageFormat.Dib) {
            if (!OfficeImagePngConverter.TryConvertDibToPng(image.Data, out payload)) return false;
            fileName = "rtf-image.png";
            return true;
        }

        OfficeImageFormat expected = image.Format switch {
            OfficeImageFormat.Png => OfficeImageFormat.Png,
            OfficeImageFormat.Jpeg => OfficeImageFormat.Jpeg,
            OfficeImageFormat.Wmf => OfficeImageFormat.Wmf,
            OfficeImageFormat.Emf => OfficeImageFormat.Emf,
            _ => OfficeImageFormat.Unknown
        };
        if (expected == OfficeImageFormat.Unknown ||
            !OfficeImageReader.TryValidateContent(image.Data, OfficeImageInfo.GetDefaultExtension(expected), out OfficeImageInfo info) ||
            info.Format != expected) {
            return false;
        }

        payload = image.Data;
        fileName = "rtf-image" + OfficeImageInfo.GetDefaultExtension(expected);
        return true;
    }

    private static int? ToTwips(double? pixels) {
        if (!pixels.HasValue) return null;
        return (int)Math.Round(pixels.Value * TwipsPerPixel, MidpointRounding.AwayFromZero);
    }

}
