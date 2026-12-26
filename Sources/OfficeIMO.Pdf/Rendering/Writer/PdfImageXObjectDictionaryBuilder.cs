using System.Globalization;

namespace OfficeIMO.Pdf;

internal static class PdfImageXObjectDictionaryBuilder {
    internal static string BuildStreamDictionary(PdfWriter.PdfImageStream image, int? softMaskObjectId = null, int? iccProfileObjectId = null) {
        ValidateImageStream(image);
        string softMask = softMaskObjectId.HasValue
            ? (image.SoftMask?.IsStencilMask == true ? " /Mask " : " /SMask ") + PdfSyntaxEscaper.IndirectReference(softMaskObjectId.Value)
            : string.Empty;

        return "<< /Type /XObject /Subtype /Image /Width " +
               image.PixelWidth.ToString(CultureInfo.InvariantCulture) +
               " /Height " +
               image.PixelHeight.ToString(CultureInfo.InvariantCulture) +
               ResolveDictionarySuffix(image, iccProfileObjectId) +
               softMask +
               " /Length " +
               image.Data.Length.ToString(CultureInfo.InvariantCulture) +
               " >>";
    }

    internal static PdfStream BuildStreamObject(PdfWriter.PdfImageStream image, int? softMaskObjectNumber = null, int? iccProfileObjectNumber = null) {
        ValidateImageStream(image);

        var dictionary = new PdfDictionary();
        dictionary.Items["Type"] = new PdfName("XObject");
        dictionary.Items["Subtype"] = new PdfName("Image");
        dictionary.Items["Width"] = new PdfNumber(image.PixelWidth);
        dictionary.Items["Height"] = new PdfNumber(image.PixelHeight);
        dictionary.Items["BitsPerComponent"] = new PdfNumber(image.BitsPerComponent);

        PdfObject baseColorSpace;
        if (image.IccProfile != null) {
            if (!iccProfileObjectNumber.HasValue) throw new InvalidOperationException("An ICC image requires an indirect profile resource.");
            var icc = new PdfArray();
            icc.Items.Add(new PdfName("ICCBased"));
            icc.Items.Add(new PdfReference(iccProfileObjectNumber.Value, 0));
            baseColorSpace = icc;
        } else {
            baseColorSpace = new PdfName(image.DictionarySuffix.Contains("/DeviceGray") ? "DeviceGray" :
                image.DictionarySuffix.Contains("/DeviceCMYK") ? "DeviceCMYK" : "DeviceRGB");
        }
        if (image.IndexedPalette != null) {
            var indexed = new PdfArray();
            indexed.Items.Add(new PdfName("Indexed"));
            indexed.Items.Add(baseColorSpace);
            indexed.Items.Add(new PdfNumber(image.IndexedPalette.Length / 3 - 1));
            indexed.Items.Add(new PdfStringObj(image.IndexedPalette));
            dictionary.Items["ColorSpace"] = indexed;
        } else {
            dictionary.Items["ColorSpace"] = baseColorSpace;
        }

        if (image.DictionarySuffix.Contains("/CCITTFaxDecode")) {
            dictionary.Items["Filter"] = new PdfName("CCITTFaxDecode");
            var parameters = new PdfDictionary();
            parameters.Items["K"] = new PdfNumber(-1);
            parameters.Items["Columns"] = new PdfNumber(image.PixelWidth);
            parameters.Items["Rows"] = new PdfNumber(image.PixelHeight);
            dictionary.Items["DecodeParms"] = parameters;
        } else if (image.DictionarySuffix.Contains("/FlateDecode")) {
            dictionary.Items["Filter"] = new PdfName("FlateDecode");
            var decodeParms = new PdfDictionary();
            decodeParms.Items["Predictor"] = new PdfNumber(15);
            decodeParms.Items["Colors"] = new PdfNumber(
                image.IndexedPalette != null || image.DictionarySuffix.Contains("/DeviceGray")
                    ? 1
                    : image.DictionarySuffix.Contains("/DeviceCMYK") ? 4 : 3);
            decodeParms.Items["BitsPerComponent"] = new PdfNumber(image.BitsPerComponent);
            decodeParms.Items["Columns"] = new PdfNumber(image.PixelWidth);
            dictionary.Items["DecodeParms"] = decodeParms;
        } else {
            dictionary.Items["Filter"] = new PdfName("DCTDecode");
        }

        if (image.DictionarySuffix.Contains("/Interpolate true")) dictionary.Items["Interpolate"] = new PdfBoolean(true);
        if (softMaskObjectNumber.HasValue) {
            dictionary.Items[image.SoftMask?.IsStencilMask == true ? "Mask" : "SMask"] = new PdfReference(softMaskObjectNumber.Value, 0);
        }

        return new PdfStream(dictionary, image.Data);
    }

    private static string ResolveDictionarySuffix(PdfWriter.PdfImageStream image, int? iccProfileObjectId) {
        if (image.IccProfile == null) return image.DictionarySuffix;
        if (!iccProfileObjectId.HasValue) throw new InvalidOperationException("An ICC image requires an indirect profile resource.");
        string alternate = PdfWriter.GetImageIccAlternate(image);
        return image.DictionarySuffix.Replace(alternate,
            "[/ICCBased " + PdfSyntaxEscaper.IndirectReference(iccProfileObjectId.Value) + "]");
    }

    private static void ValidateImageStream(PdfWriter.PdfImageStream image) {
        Guard.NotNull(image, nameof(image));
        Guard.NotNullOrEmpty(image.Data, nameof(image.Data));
        Guard.NotNullOrWhiteSpace(image.DictionarySuffix, nameof(image.DictionarySuffix));
        if (image.PixelWidth <= 0) {
            throw new ArgumentOutOfRangeException(nameof(image), image.PixelWidth, "PDF image width must be positive.");
        }

        if (image.PixelHeight <= 0) {
            throw new ArgumentOutOfRangeException(nameof(image), image.PixelHeight, "PDF image height must be positive.");
        }
    }
}
