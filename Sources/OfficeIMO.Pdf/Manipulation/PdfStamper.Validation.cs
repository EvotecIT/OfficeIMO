namespace OfficeIMO.Pdf;

internal static partial class PdfStamper {
    private static int[] ResolveTargetPages(OfficePageSelector? targetPages, int pageCount) =>
        targetPages is null
            ? Enumerable.Range(1, pageCount).ToArray()
            : targetPages.Resolve(pageCount).Distinct().ToArray();

    private static void ValidateOptions(PdfTextStampOptions options) {
        if (options.FontSize.ToEmus() <= 0) {
            throw new ArgumentOutOfRangeException(nameof(options), "Font size must be a positive finite value.");
        }

        if (double.IsNaN(options.Rotation) ||
            double.IsInfinity(options.Rotation)) {
            throw new ArgumentOutOfRangeException(nameof(options), "Text stamp rotation must be finite.");
        }
    }
    private static void ValidateImageOptions(PdfImageStampOptions options) {
        if (options.Width.HasValue && options.Width.Value.ToEmus() <= 0) {
            throw new ArgumentOutOfRangeException(nameof(options), "Image stamp width must be a positive finite value.");
        }

        if (options.Height.HasValue && options.Height.Value.ToEmus() <= 0) {
            throw new ArgumentOutOfRangeException(nameof(options), "Image stamp height must be a positive finite value.");
        }

        if (double.IsNaN(options.Rotation) ||
            double.IsInfinity(options.Rotation)) {
            throw new ArgumentOutOfRangeException(nameof(options), "Image stamp rotation must be finite.");
        }
    }
}
