using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private static bool ShouldMirrorNativeMargins(WordSection section, WordPdfExportOptions? options) =>
            options?.EffectiveMargins == null && section._document.Settings.MirrorMargins &&
            !section._document.Settings.GutterAtTop;

        private static global::OfficeIMO.OfficePageSize GetNativePageSize(WordSection section, WordPdfExportOptions? options) {
            global::OfficeIMO.OfficePageSize size;
            if (options?.EffectivePageSize != null) {
                size = options.EffectivePageSize.Value;
                if (options.Orientation == null) {
                    return size;
                }
            } else if (section.PageSetup.Size.Width?.ToTwips() > 0 && section.PageSetup.Size.Height?.ToTwips() > 0) {
                size = new global::OfficeIMO.OfficePageSize(
                    OfficeIMO.OfficeLength.Points(ClampNativePageDimension(section.PageSetup.Size.Width.GetValueOrDefault().ToPoints())),
                    OfficeIMO.OfficeLength.Points(ClampNativePageDimension(section.PageSetup.Size.Height.GetValueOrDefault().ToPoints())));
                // The stored physical dimensions already describe the page, even when
                // the optional orientation flag is absent. Only an export override
                // should normalize these dimensions into another orientation.
                if (options?.Orientation == null && options?.FallbackOrientation == null) return size;
            } else if (WordPageSizes.GetDefinition(section.PageSetup.Size.PageSize.GetValueOrDefault()) is { } definition) {
                size = new global::OfficeIMO.OfficePageSize(definition.Width, definition.Height);
            } else if (options?.FallbackPageSize.HasValue == true) {
                size = options.FallbackPageSize.Value;
                // Physical fallback dimensions already carry their orientation. An absent
                // source flag must not manufacture a portrait override.
                if (options.Orientation == null && options.FallbackOrientation == null &&
                    section.Node().WChild("pgSz").WAttr("orient") == null) return size;
            } else {
                // Without a stored page size Word uses its built-in section default, US Letter.
                size = global::OfficeIMO.OfficePageSizes.Letter;
            }

            OfficePageOrientation orientation;
            if (options?.Orientation != null) {
                orientation = options.Orientation.Value;
            } else if (section.PageSetup.Size.Orientation == OfficePageOrientation.Landscape) {
                orientation = OfficePageOrientation.Landscape;
            } else if (options?.FallbackOrientation != null) {
                orientation = options.FallbackOrientation == OfficePageOrientation.Landscape ? OfficePageOrientation.Landscape : OfficePageOrientation.Portrait;
            } else {
                orientation = OfficePageOrientation.Portrait;
            }

            return orientation == OfficePageOrientation.Landscape ? size.Landscape() : size.Portrait();
        }

        private static global::OfficeIMO.OfficeInsets GetNativeMargins(WordSection section, WordPdfExportOptions? options) {
            return GetNativeMargins(section, options, GetNativeHeaderFooterMarginExpansion(section, options));
        }

        private static global::OfficeIMO.OfficeInsets GetNativeMargins(WordSection section, WordPdfExportOptions? options, (double Header, double Footer) headerFooterMarginExpansion) {
            if (options?.EffectiveMargins != null) {
                return options.EffectiveMargins.Value;
            }

            // A negative top or bottom margin fixes the body at its absolute value: headers and footers
            // don't push the body text, so the running-story expansion doesn't apply on that side.
            double signedTop = section.PageSetup.Margins.Top.GetValueOrDefault().ToPoints();
            double signedBottom = section.PageSetup.Margins.Bottom.GetValueOrDefault().ToPoints();
            double left = Math.Abs(section.PageSetup.Margins.Left.GetValueOrDefault().ToPoints());
            double top = Math.Abs(signedTop) + (signedTop < 0 ? 0D : headerFooterMarginExpansion.Header);
            double right = Math.Abs(section.PageSetup.Margins.Right.GetValueOrDefault().ToPoints());
            double bottom = Math.Abs(signedBottom) + (signedBottom < 0 ? 0D : headerFooterMarginExpansion.Footer);
            double gutter = Math.Abs(section.PageSetup.Margins.Gutter.GetValueOrDefault().ToPoints());
            if (section._document.Settings.GutterAtTop) top += gutter;
            else if (section.RtlGutter) right += gutter;
            else left += gutter;
            global::OfficeIMO.OfficePageSize pageSize = GetNativePageSize(section, options);
            FitNativeMarginPair(ref left, ref right, pageSize.Width.ToPoints());
            FitNativeMarginPair(ref top, ref bottom, pageSize.Height.ToPoints());
            return new global::OfficeIMO.OfficeInsets(OfficeIMO.OfficeLength.Points(left),OfficeIMO.OfficeLength.Points(top),OfficeIMO.OfficeLength.Points(right),OfficeIMO.OfficeLength.Points(bottom));
        }

        // Word's largest page is 22 inches on either side; larger stored values are clamped to it.
        private const double NativeMaximumPageDimension = 22D * 72D;

        // Opposite margins always leave the body at least this much room.
        private const double NativeMinimumBodyExtent = 36D;

        private static double ClampNativePageDimension(double points) => Math.Min(points, NativeMaximumPageDimension);

        private static void FitNativeMarginPair(ref double first, ref double second, double pageExtent) {
            // Margins that leave any body keep their values; only margins that meet or pass the
            // page edge are scaled down to leave a minimal body.
            double total = first + second;
            if (total < pageExtent || total <= 0D) return;
            double available = Math.Max(0D, pageExtent - Math.Min(NativeMinimumBodyExtent, pageExtent / 2D));
            first = available * (first / total);
            second = available - first;
        }
    }
}