using OfficeIMO.Drawing;

namespace OfficeIMO.Visio {
    // Layout and geometry helpers for Visio pages, shapes, and selections.
    public static partial class VisioLayoutExtensions {
        /// <summary>
        /// Resizes a shape to fit its plain text using deterministic OfficeIMO.Drawing measurement.
        /// </summary>
        /// <param name="shape">Shape to resize.</param>
        /// <param name="fontInfo">Font descriptor used for measurement. Uses Office default when omitted.</param>
        /// <param name="horizontalPadding">Horizontal padding. Defaults to 0.25 inch.</param>
        /// <param name="verticalPadding">Vertical padding. Defaults to 0.14 inch.</param>
        /// <param name="minimumWidth">Minimum resulting width. Defaults to 0.5 inch.</param>
        /// <param name="minimumHeight">Minimum resulting height. Defaults to 0.3 inch.</param>
        public static VisioShape ResizeToText(this VisioShape shape, OfficeFontInfo? fontInfo = null, OfficeLength? horizontalPadding = null, OfficeLength? verticalPadding = null, OfficeLength? minimumWidth = null, OfficeLength? minimumHeight = null) {
            return shape.ResizeToTextInches(fontInfo, horizontalPadding?.ToInches() ?? DefaultHorizontalPadding, verticalPadding?.ToInches() ?? DefaultVerticalPadding, minimumWidth?.ToInches() ?? 0.5D, minimumHeight?.ToInches() ?? 0.3D);
        }

        internal static VisioShape ResizeToTextInches(this VisioShape shape, OfficeFontInfo? fontInfo = null, double horizontalPadding = DefaultHorizontalPadding, double verticalPadding = DefaultVerticalPadding, double minimumWidth = 0.5D, double minimumHeight = 0.3D) {
            ArgumentNullException.ThrowIfNull(shape);

            ValidateTextResizeArguments(horizontalPadding, verticalPadding, minimumWidth, minimumHeight);
            (double width, double height) = MeasureTextBox(
                shape.Text,
                fontInfo ?? CreateFontInfo(shape.TextStyle),
                horizontalPadding,
                verticalPadding,
                minimumWidth,
                minimumHeight,
                maximumWidth: null,
                shape.TextStyle);

            shape.WidthInches = width;
            shape.HeightInches = height;
            shape.LocPinXInches = shape.WidthInches / 2D;
            shape.LocPinYInches = shape.HeightInches / 2D;
            return shape;
        }

        /// <summary>
        /// Resizes selected shapes to fit their plain text using deterministic OfficeIMO.Drawing measurement.
        /// </summary>
        /// <param name="selection">Selection to resize.</param>
        /// <param name="fontInfo">Font descriptor used for measurement. Uses Office default when omitted.</param>
        /// <param name="horizontalPadding">Horizontal padding. Defaults to 0.25 inch.</param>
        /// <param name="verticalPadding">Vertical padding. Defaults to 0.14 inch.</param>
        /// <param name="minimumWidth">Minimum resulting width. Defaults to 0.5 inch.</param>
        /// <param name="minimumHeight">Minimum resulting height. Defaults to 0.3 inch.</param>
        public static VisioShapeSelection ResizeToText(this VisioShapeSelection selection, OfficeFontInfo? fontInfo = null, OfficeLength? horizontalPadding = null, OfficeLength? verticalPadding = null, OfficeLength? minimumWidth = null, OfficeLength? minimumHeight = null) {
            ArgumentNullException.ThrowIfNull(selection);

            foreach (VisioShape shape in selection) {
                shape.ResizeToText(fontInfo, horizontalPadding, verticalPadding, minimumWidth, minimumHeight);
            }

            return selection;
        }

        /// <summary>
        /// Resizes a connector label text box to fit its plain text using deterministic OfficeIMO.Drawing measurement.
        /// </summary>
        /// <param name="connector">Connector whose label box should be resized.</param>
        /// <param name="fontInfo">Font descriptor used for measurement. Uses connector text style, then Office default, when omitted.</param>
        /// <param name="horizontalPadding">Horizontal padding. Defaults to 0.12 inch.</param>
        /// <param name="verticalPadding">Vertical padding. Defaults to 0.06 inch.</param>
        /// <param name="minimumWidth">Minimum resulting label width. Defaults to 0.45 inch.</param>
        /// <param name="minimumHeight">Minimum resulting label height. Defaults to 0.22 inch.</param>
        /// <param name="maximumWidth">Optional maximum label width. Text wraps by words when supplied.</param>
        public static VisioConnector ResizeLabelToText(this VisioConnector connector, OfficeFontInfo? fontInfo = null, OfficeLength? horizontalPadding = null, OfficeLength? verticalPadding = null, OfficeLength? minimumWidth = null, OfficeLength? minimumHeight = null, OfficeLength? maximumWidth = null) {
            return connector.ResizeLabelToTextInches(fontInfo, horizontalPadding?.ToInches() ?? 0.12D, verticalPadding?.ToInches() ?? 0.06D, minimumWidth?.ToInches() ?? 0.45D, minimumHeight?.ToInches() ?? 0.22D, maximumWidth?.ToInches());
        }

        internal static VisioConnector ResizeLabelToTextInches(this VisioConnector connector, OfficeFontInfo? fontInfo = null, double horizontalPadding = 0.12D, double verticalPadding = 0.06D, double minimumWidth = 0.45D, double minimumHeight = 0.22D, double? maximumWidth = null) {
            ArgumentNullException.ThrowIfNull(connector);

            ValidateTextResizeArguments(horizontalPadding, verticalPadding, minimumWidth, minimumHeight);
            if (maximumWidth.HasValue && maximumWidth.Value <= 0) {
                throw new ArgumentOutOfRangeException(nameof(maximumWidth), "Maximum width must be positive.");
            }

            VisioConnectorLabelPlacement placement = connector.LabelPlacement ?? VisioConnectorLabelPlacement.Along(0.5D);
            (double width, double height) = MeasureTextBox(
                connector.Label,
                fontInfo ?? CreateFontInfo(connector.TextStyle),
                horizontalPadding,
                verticalPadding,
                minimumWidth,
                minimumHeight,
                maximumWidth,
                connector.TextStyle);

            VisioConnectorLabelFrame.SetMeasuredDimensions(connector, placement, width, height);
            connector.LabelPlacement = placement;
            return connector;
        }

        /// <summary>
        /// Resizes selected connector label text boxes to fit their plain text using deterministic OfficeIMO.Drawing measurement.
        /// </summary>
        /// <param name="selection">Connector selection.</param>
        /// <param name="fontInfo">Font descriptor used for measurement. Uses connector text style, then Office default, when omitted.</param>
        /// <param name="horizontalPadding">Horizontal padding. Defaults to 0.12 inch.</param>
        /// <param name="verticalPadding">Vertical padding. Defaults to 0.06 inch.</param>
        /// <param name="minimumWidth">Minimum resulting label width. Defaults to 0.45 inch.</param>
        /// <param name="minimumHeight">Minimum resulting label height. Defaults to 0.22 inch.</param>
        /// <param name="maximumWidth">Optional maximum label width. Text wraps by words when supplied.</param>
        public static VisioConnectorSelection ResizeLabelsToText(this VisioConnectorSelection selection, OfficeFontInfo? fontInfo = null, OfficeLength? horizontalPadding = null, OfficeLength? verticalPadding = null, OfficeLength? minimumWidth = null, OfficeLength? minimumHeight = null, OfficeLength? maximumWidth = null) {
            ArgumentNullException.ThrowIfNull(selection);

            foreach (VisioConnector connector in selection) {
                connector.ResizeLabelToText(fontInfo, horizontalPadding, verticalPadding, minimumWidth, minimumHeight, maximumWidth);
            }

            return selection;
        }

        /// <summary>
        /// Measures wrapped text at a fixed width in inches, retaining the text style's margins
        /// and the standard layout padding used when sizing native text shapes.
        /// </summary>
        internal static double MeasureTextHeight(string? text, VisioTextStyle textStyle, double width, double minimumHeight) {
            return MeasureTextBox(
                text,
                CreateFontInfo(textStyle),
                DefaultHorizontalPadding,
                DefaultVerticalPadding,
                minimumWidth: width,
                minimumHeight,
                maximumWidth: width,
                textStyle).Height;
        }


        private static void ValidateTextResizeArguments(double horizontalPadding, double verticalPadding, double minimumWidth, double minimumHeight) {
            if (horizontalPadding < 0) {
                throw new ArgumentOutOfRangeException(nameof(horizontalPadding), "Padding cannot be negative.");
            }

            if (verticalPadding < 0) {
                throw new ArgumentOutOfRangeException(nameof(verticalPadding), "Padding cannot be negative.");
            }

            if (minimumWidth < 0) {
                throw new ArgumentOutOfRangeException(nameof(minimumWidth), "Minimum size cannot be negative.");
            }

            if (minimumHeight < 0) {
                throw new ArgumentOutOfRangeException(nameof(minimumHeight), "Minimum size cannot be negative.");
            }
        }

        private static (double Width, double Height) MeasureTextBox(
            string? text,
            OfficeFontInfo fontInfo,
            double horizontalPadding,
            double verticalPadding,
            double minimumWidth,
            double minimumHeight,
            double? maximumWidth,
            VisioTextStyle? textStyle) {
            OfficeTextMeasurer measurer = OfficeTextMeasurer.Create(fontInfo);
            OfficeTextMeasurementStyle style = measurer.CreateStyle(fontInfo);
            double horizontalMargins = (textStyle?.LeftMarginInches ?? 0D) + (textStyle?.RightMarginInches ?? 0D);
            double verticalMargins = (textStyle?.TopMarginInches ?? 0D) + (textStyle?.BottomMarginInches ?? 0D);
            double fixedWidth = horizontalPadding * 2D + horizontalMargins;
            double fixedHeight = verticalPadding * 2D + verticalMargins;
            double? maximumContentWidthPixels = null;
            if (maximumWidth.HasValue) {
                double contentWidth = Math.Max(0.01D, maximumWidth.Value - fixedWidth);
                maximumContentWidthPixels = contentWidth * style.Dpi;
            }

            IReadOnlyList<OfficeTextLine> lines = maximumContentWidthPixels.HasValue
                ? OfficeTextLayoutEngine.WrapLines(
                    text,
                    style.FontSizePixels,
                    maximumContentWidthPixels.Value,
                    (value, _) => measurer.MeasureWidth(value, style))
                : OfficeTextLayoutEngine.MeasureUnwrappedLines(
                    text,
                    style.FontSizePixels,
                    (value, _) => measurer.MeasureWidth(value, style));
            double maxWidthPixels = OfficeTextLayoutEngine.MeasureMaxLineWidth(lines);
            double lineHeightPixels = measurer.MeasureLineHeight(style);
            double measuredWidth = maxWidthPixels / style.Dpi + fixedWidth;
            double measuredHeight = (lineHeightPixels * Math.Max(1, lines.Count)) / style.Dpi + fixedHeight;
            double width = Math.Max(minimumWidth, measuredWidth);
            if (maximumWidth.HasValue) {
                width = Math.Min(Math.Max(minimumWidth, maximumWidth.Value), width);
            }

            return (width, Math.Max(minimumHeight, measuredHeight));
        }

        private static OfficeFontInfo CreateFontInfo(VisioTextStyle? textStyle) {
            if (textStyle == null) {
                return OfficeFontInfo.Default;
            }

            OfficeFontStyle style = OfficeFontStyle.Regular;
            if (textStyle.Bold == true) {
                style |= OfficeFontStyle.Bold;
            }

            if (textStyle.Italic == true) {
                style |= OfficeFontStyle.Italic;
            }

            if (textStyle.Underline == true) {
                style |= OfficeFontStyle.Underline;
            }

            return new OfficeFontInfo(
                string.IsNullOrWhiteSpace(textStyle.FontFamily) ? OfficeFontInfo.Default.FamilyName : textStyle.FontFamily,
                textStyle.FontSizePoints ?? OfficeFontInfo.Default.Size,
                style);
        }

    }
}
