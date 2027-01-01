using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static void ApplyWorksheetHeaderFooter(PdfCore.PdfPageBuilder page, ExcelSheet.ExcelHeaderFooterInfo? headerFooter, string sheetName, string? workbookPath, ExcelPdfExportOptions options, ExcelSheetPageSetup? pageSetup = null, double printScale = 1D) {
            if (headerFooter == null) {
                return;
            }

            page.Options.WrapsRunningTextAtMargins = true;
            // The text shrinks and grows with the sheet, unless the sheet says otherwise.
            double textScale = pageSetup?.ScaleHeaderFooterWithDocument == false ? 1D : printScale;
            PreparedHeaderFooterImages preparedImages = PrepareHeaderFooterImages(headerFooter, sheetName, options);
            global::OfficeIMO.OfficeInsets pageMargins = GetEffectiveMargins(options, pageSetup);
            double pageWidth = GetEffectivePageSize(options, pageSetup).Width.ToPoints();
            // Header pictures stand inline on the header line, which starts at the header margin,
            // so the room they have is the band between the header margin and the sheet.
            double headerMarginPoints = GetHeaderFooterMarginPoints(pageSetup, header: true);
            // Keep the line's descent and a small gap clear of the sheet below it.
            double headerLineClearance = (options.RunningLineFontSize ?? options.PdfOptions?.PageSetup.Header.FontSize.ToPoints() ?? DefaultHeaderFooterFontSize) * 0.25D + 3D;

            HeaderFooterZones? headerZones = options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters) ? ConvertHeaderFooterZones(headerFooter.HeaderLeft, headerFooter.HeaderCenter, headerFooter.HeaderRight, sheetName, workbookPath, options, "header") : null;
            var firstHeaderZones = options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters) && headerFooter.DifferentFirstPage
                ? ConvertHeaderFooterZones(headerFooter.FirstHeaderLeft, headerFooter.FirstHeaderCenter, headerFooter.FirstHeaderRight, sheetName, workbookPath, options, "first-page header")
                : null;
            var evenHeaderZones = options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters) && headerFooter.DifferentOddAndEvenPages
                ? ConvertHeaderFooterZones(headerFooter.EvenHeaderLeft, headerFooter.EvenHeaderCenter, headerFooter.EvenHeaderRight, sheetName, workbookPath, options, "even-page header")
                : null;
            double headerExtent = PlaceSections(ref headerZones, ref firstHeaderZones, ref evenHeaderZones, header: true, textScale, options);
            bool hasFirstHeaderVariant = options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters) && headerFooter.DifferentFirstPage;
            bool hasEvenHeaderVariant = options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters) && headerFooter.DifferentOddAndEvenPages;
            if (HasAnyText(headerZones) || hasFirstHeaderVariant || hasEvenHeaderVariant || preparedImages.HasHeaderImages) {
                HeaderFooterRun[] headerRuns = new[] { headerZones, firstHeaderZones, evenHeaderZones }.Where(HasAnyText).SelectMany(zones => zones!.Runs).ToArray();
                // Text of one formatting is set as a plain line, and other text piece by piece.
                HeaderFooterTextStyle? headerStyle = ResolveLineStyle(headerRuns);
                bool headerStyled = headerStyle == null && headerRuns.Length > 0;
                headerStyle = headerStyled ? MixedLineStyle(header: true, textScale, options) : WithBodyFont(headerStyle ?? new HeaderFooterTextStyle(), options);
                page.Header(header => {
                    ApplyHeaderFooterStyle(header, headerStyle);
                    if (HasAnyText(headerZones)) {
                        if (headerStyled) header.StyledZones(text => Append(text, headerZones!.Left, options), text => Append(text, headerZones!.Center, options), text => Append(text, headerZones!.Right, options));
                        else header.Zones(PlainText(headerZones!.Left), PlainText(headerZones.Center), PlainText(headerZones.Right));
                    }

                    if (HasAnyText(firstHeaderZones)) {
                        if (headerStyled) header.FirstPageStyledZones(text => Append(text, firstHeaderZones!.Left, options), text => Append(text, firstHeaderZones!.Center, options), text => Append(text, firstHeaderZones!.Right, options));
                        else header.FirstPageZones(PlainText(firstHeaderZones!.Left), PlainText(firstHeaderZones.Center), PlainText(firstHeaderZones.Right));
                    } else if (hasFirstHeaderVariant) {
                        header.FirstPageText(string.Empty);
                    }

                    if (HasAnyText(evenHeaderZones)) {
                        if (headerStyled) header.EvenPagesStyledZones(text => Append(text, evenHeaderZones!.Left, options), text => Append(text, evenHeaderZones!.Center, options), text => Append(text, evenHeaderZones!.Right, options));
                        else header.EvenPagesZones(PlainText(evenHeaderZones!.Left), PlainText(evenHeaderZones.Center), PlainText(evenHeaderZones.Right));
                    } else if (hasEvenHeaderVariant) {
                        header.EvenPagesText(string.Empty);
                    }

                    FitHeaderFooterImagesToMargin(preparedImages, header: true, Math.Max(0D, pageMargins.Top.ToPoints() - headerMarginPoints - headerLineClearance) + HeaderTextAllowance, pageWidth, pageMargins, header.MeasureTextWidth, sheetName, options);
                    double tallestHeaderImage = new[] { preparedImages.HeaderLeft, preparedImages.HeaderCenter, preparedImages.HeaderRight }
                        .Where(image => image != null).Select(image => image!.HeightPoints).DefaultIfEmpty(0D).Max();
                    double headerOffset = ResolveHeaderLineOffset(pageMargins.Top.ToPoints(), headerMarginPoints, headerExtent, tallestHeaderImage);
                    header.Offset(OfficeLength.Points(headerOffset));
                    AddHeaderImage(header, preparedImages.HeaderLeft, global::OfficeIMO.OfficeAlignment.Left, headerFooter.HeaderLeft, headerFooter.FirstHeaderLeft, headerFooter.EvenHeaderLeft);
                    AddHeaderImage(header, preparedImages.HeaderCenter, global::OfficeIMO.OfficeAlignment.Center, headerFooter.HeaderCenter, headerFooter.FirstHeaderCenter, headerFooter.EvenHeaderCenter);
                    AddHeaderImage(header, preparedImages.HeaderRight, global::OfficeIMO.OfficeAlignment.Right, headerFooter.HeaderRight, headerFooter.FirstHeaderRight, headerFooter.EvenHeaderRight);
                });
            }

            HeaderFooterZones? footerZones = options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters) ? ConvertHeaderFooterZones(headerFooter.FooterLeft, headerFooter.FooterCenter, headerFooter.FooterRight, sheetName, workbookPath, options, "footer") : null;
            var firstFooterZones = options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters) && headerFooter.DifferentFirstPage
                ? ConvertHeaderFooterZones(headerFooter.FirstFooterLeft, headerFooter.FirstFooterCenter, headerFooter.FirstFooterRight, sheetName, workbookPath, options, "first-page footer")
                : null;
            var evenFooterZones = options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters) && headerFooter.DifferentOddAndEvenPages
                ? ConvertHeaderFooterZones(headerFooter.EvenFooterLeft, headerFooter.EvenFooterCenter, headerFooter.EvenFooterRight, sheetName, workbookPath, options, "even-page footer")
                : null;
            double footerExtent = PlaceSections(ref footerZones, ref firstFooterZones, ref evenFooterZones, header: false, textScale, options);
            bool hasFirstFooterVariant = options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters) && headerFooter.DifferentFirstPage;
            bool hasEvenFooterVariant = options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters) && headerFooter.DifferentOddAndEvenPages;
            if (HasAnyText(footerZones) || hasFirstFooterVariant || hasEvenFooterVariant || preparedImages.HasFooterImages) {
                HeaderFooterRun[] footerRuns = new[] { footerZones, firstFooterZones, evenFooterZones }.Where(HasAnyText).SelectMany(zones => zones!.Runs).ToArray();
                // Text of one formatting is set as a plain line, and other text piece by piece.
                HeaderFooterTextStyle? footerStyle = ResolveLineStyle(footerRuns);
                bool footerStyled = footerStyle == null && footerRuns.Length > 0;
                footerStyle = footerStyled ? MixedLineStyle(header: false, textScale, options) : WithBodyFont(footerStyle ?? new HeaderFooterTextStyle(), options);
                page.Footer(footer => {
                    ApplyHeaderFooterStyle(footer, footerStyle);
                    if (HasAnyText(footerZones)) {
                        if (footerStyled) footer.StyledZones(text => Append(text, footerZones!.Left, options), text => Append(text, footerZones!.Center, options), text => Append(text, footerZones!.Right, options));
                        else footer.Zones(PlainText(footerZones!.Left), PlainText(footerZones.Center), PlainText(footerZones.Right));
                    }

                    if (HasAnyText(firstFooterZones)) {
                        if (footerStyled) footer.FirstPageStyledZones(text => Append(text, firstFooterZones!.Left, options), text => Append(text, firstFooterZones!.Center, options), text => Append(text, firstFooterZones!.Right, options));
                        else footer.FirstPageZones(PlainText(firstFooterZones!.Left), PlainText(firstFooterZones.Center), PlainText(firstFooterZones.Right));
                    } else if (hasFirstFooterVariant) {
                        footer.FirstPageText(string.Empty);
                    }

                    if (HasAnyText(evenFooterZones)) {
                        if (footerStyled) footer.EvenPagesStyledZones(text => Append(text, evenFooterZones!.Left, options), text => Append(text, evenFooterZones!.Center, options), text => Append(text, evenFooterZones!.Right, options));
                        else footer.EvenPagesZones(PlainText(evenFooterZones!.Left), PlainText(evenFooterZones.Center), PlainText(evenFooterZones.Right));
                    } else if (hasEvenFooterVariant) {
                        footer.EvenPagesText(string.Empty);
                    }

                    double? footerImageOffset = FitHeaderFooterImagesToMargin(preparedImages, header: false, pageMargins.Bottom.ToPoints(), pageWidth, pageMargins, footer.MeasureTextWidth, sheetName, options);
                    double footerOffset = ResolveFooterLineOffset(pageMargins.Bottom.ToPoints(), GetHeaderFooterMarginPoints(pageSetup, header: false), footerExtent, footerImageOffset);
                    footer.Offset(OfficeLength.Points(footerOffset));
                    AddFooterImage(footer, preparedImages.FooterLeft, global::OfficeIMO.OfficeAlignment.Left, headerFooter.FooterLeft, headerFooter.FirstFooterLeft, headerFooter.EvenFooterLeft);
                    AddFooterImage(footer, preparedImages.FooterCenter, global::OfficeIMO.OfficeAlignment.Center, headerFooter.FooterCenter, headerFooter.FirstFooterCenter, headerFooter.EvenFooterCenter);
                    AddFooterImage(footer, preparedImages.FooterRight, global::OfficeIMO.OfficeAlignment.Right, headerFooter.FooterRight, headerFooter.FirstFooterRight, headerFooter.EvenFooterRight);
                });
            }
        }

        private static void AddHeaderImage(PdfCore.PdfHeaderBuilder header, PreparedHeaderFooterImage? image, global::OfficeIMO.OfficeAlignment align, string defaultZone, string firstZone, string evenZone) {
            if (image != null) {
                bool defaultHasImage = HasPicturePlaceholder(defaultZone);
                bool firstHasImage = HasPicturePlaceholder(firstZone);
                bool evenHasImage = HasPicturePlaceholder(evenZone);
                bool hasSpecificPlaceholder = defaultHasImage || firstHasImage || evenHasImage;
                if (!hasSpecificPlaceholder || defaultHasImage) {
                    header.Image(CreateInlineHeaderImage(image, align, defaultZone));
                }

                if (firstHasImage) {
                    header.FirstPageImage(CreateInlineHeaderImage(image, align, firstZone));
                }

                if (evenHasImage) {
                    header.EvenPagesImage(CreateInlineHeaderImage(image, align, evenZone));
                }
            }
        }

        // Excel sets a header picture inline with the section's text, standing on its baseline.
        private static PdfCore.PdfHeaderFooterImage CreateInlineHeaderImage(PreparedHeaderFooterImage image, global::OfficeIMO.OfficeAlignment align, string? zone) =>
            new PdfCore.PdfHeaderFooterImage(image.Bytes, OfficeLength.Points(image.WidthPoints), OfficeLength.Points(image.HeightPoints), new PdfCore.PdfImageStyle { Alignment = align }) {
                RestsOnHeaderBaseline = true,
                PrecedesText = PicturePrecedesText(zone)
            };

        private static PdfCore.PdfHeaderFooterImage CreateFooterImage(PreparedHeaderFooterImage image, global::OfficeIMO.OfficeAlignment align, string? zone) =>
            new PdfCore.PdfHeaderFooterImage(image.Bytes, OfficeLength.Points(image.WidthPoints), OfficeLength.Points(image.HeightPoints), new PdfCore.PdfImageStyle { Alignment = align }) {
                PrecedesText = PicturePrecedesText(zone)
            };


        private static void AddFooterImage(PdfCore.PdfFooterBuilder footer, PreparedHeaderFooterImage? image, global::OfficeIMO.OfficeAlignment align, string defaultZone, string firstZone, string evenZone) {
            if (image != null) {
                bool defaultHasImage = HasPicturePlaceholder(defaultZone);
                bool firstHasImage = HasPicturePlaceholder(firstZone);
                bool evenHasImage = HasPicturePlaceholder(evenZone);
                bool hasSpecificPlaceholder = defaultHasImage || firstHasImage || evenHasImage;
                if (!hasSpecificPlaceholder || defaultHasImage) {
                    footer.Image(CreateFooterImage(image, align, defaultZone));
                }

                if (firstHasImage) {
                    footer.FirstPageImage(CreateFooterImage(image, align, firstZone));
                }

                if (evenHasImage) {
                    footer.EvenPagesImage(CreateFooterImage(image, align, evenZone));
                }
            }
        }

        /// <summary>Whether a section starts with its picture code and goes on with text.</summary>
        private static bool PicturePrecedesText(string? zone) =>
            zone != null && zone.StartsWith("&G", StringComparison.Ordinal) && !string.IsNullOrWhiteSpace(zone.Substring(2));

        private static bool HasPicturePlaceholder(string? text) =>
            text?.IndexOf("&G", StringComparison.Ordinal) >= 0;

        private static PreparedHeaderFooterImages PrepareHeaderFooterImages(
            ExcelSheet.ExcelHeaderFooterInfo headerFooter,
            string sheetName,
            ExcelPdfExportOptions options) {
            if (!options.Uses(ExcelPdfWorksheetFeatures.HeaderFooterImages)) return new PreparedHeaderFooterImages();

            return new PreparedHeaderFooterImages {
                HeaderLeft = PrepareHeaderFooterImage(headerFooter.HeaderLeftImage, sheetName, "header left", options),
                HeaderCenter = PrepareHeaderFooterImage(headerFooter.HeaderCenterImage, sheetName, "header center", options),
                HeaderRight = PrepareHeaderFooterImage(headerFooter.HeaderRightImage, sheetName, "header right", options),
                FooterLeft = PrepareHeaderFooterImage(headerFooter.FooterLeftImage, sheetName, "footer left", options),
                FooterCenter = PrepareHeaderFooterImage(headerFooter.FooterCenterImage, sheetName, "footer center", options),
                FooterRight = PrepareHeaderFooterImage(headerFooter.FooterRightImage, sheetName, "footer right", options)
            };
        }

        private static PreparedHeaderFooterImage? PrepareHeaderFooterImage(
            ExcelHeaderFooterImageInfo? image,
            string sheetName,
            string location,
            ExcelPdfExportOptions options) {
            if (image == null) return null;
            if (image.IsOutOfRange) {
                AddWarning(options, sheetName, "worksheet-header-footer-image",
                    $"The {location} image was not exported because its size is larger than any drawing can have.", OfficeConversionLossKind.Omission);
                return null;
            }

            string? reason = null;
            if (image.Bytes.Length > 0 &&
                image.Width.ToPoints() > 0D &&
                image.Height.ToPoints() > 0D &&
                IsPdfSupportedImageContentType(image.ContentType) &&
                TryPreparePdfImageBytes(image.Bytes, image.ContentType, out byte[] preparedBytes, out reason)) {
                return new PreparedHeaderFooterImage(preparedBytes, image.Width.ToPoints(), image.Height.ToPoints());
            }

            AddWarning(
                options,
                sheetName,
                "worksheet-header-footer-image",
                $"The {location} image was not exported because it is not a supported PDF image payload. ContentType='{image.ContentType}', WidthPoints={image.Width.ToPoints().ToString(CultureInfo.InvariantCulture)}, HeightPoints={image.Height.ToPoints().ToString(CultureInfo.InvariantCulture)}, Bytes={image.Bytes.Length.ToString(CultureInfo.InvariantCulture)}. {reason}".TrimEnd());
            return null;
        }

        private static bool HasAnyText(params string?[] values) {
            foreach (string? value in values) {
                if (!string.IsNullOrWhiteSpace(value)) {
                    return true;
                }
            }

            return false;
        }

        private static bool HasAnyText(HeaderFooterZones? zones) {
            if (zones == null) {
                return false;
            }

            return zones.Runs.Any(run => !string.IsNullOrWhiteSpace(run.Text));
        }


        private static HeaderFooterZones ConvertHeaderFooterZones(string? left, string? center, string? right, string sheetName, string? workbookPath, ExcelPdfExportOptions options, string scope) {
            return new HeaderFooterZones(
                ConvertHeaderFooterText(left, sheetName, workbookPath, options, scope, "left"),
                ConvertHeaderFooterText(center, sheetName, workbookPath, options, scope, "center"),
                ConvertHeaderFooterText(right, sheetName, workbookPath, options, scope, "right"));
        }

        private static IReadOnlyList<HeaderFooterRun> ConvertHeaderFooterText(string? text, string sheetName, string? workbookPath, ExcelPdfExportOptions options, string scope, string zone) {
            if (string.IsNullOrWhiteSpace(text)) {
                return Array.Empty<HeaderFooterRun>();
            }

            var runs = new List<HeaderFooterRun>();
            var builder = new System.Text.StringBuilder(text!.Length);
            var style = new HeaderFooterTextStyle();
            bool unsupportedFormatting = false;
            DateTime? headerFooterDateTime = null;

            void Flush() {
                // Header and footer text of a PDF has no tab stops.
                if (builder.Length > 0) runs.Add(new HeaderFooterRun(HeaderFooterRunKind.Text, builder.ToString().Replace('\t', ' '), style));
                builder.Clear();
            }

            void Format(HeaderFooterTextStyle changed) {
                if (changed == style) return;
                Flush();
                style = changed;
            }

            void AppendField(HeaderFooterRunKind kind, string placeholder) {
                Flush();
                runs.Add(new HeaderFooterRun(kind, placeholder, style));
            }

            for (int i = 0; i < text.Length; i++) {
                char ch = text[i];
                if (ch != '&' || i + 1 >= text.Length) {
                    builder.Append(ch);
                    continue;
                }

                char token = text[++i];
                switch (token) {
                    case '&':
                        // A size after a doubled ampersand is read as a size, as in "&&14".
                        if (i + 1 < text.Length && char.IsDigit(text[i + 1])) {
                            if (TryReadHeaderFooterFontSize(text, i + 1, out double escapedSize, out int escapedSizeEndIndex)) {
                                Format(style with { FontSize = escapedSize });
                                i = escapedSizeEndIndex;
                            } else {
                                unsupportedFormatting = true;
                            }
                        } else {
                            builder.Append('&');
                        }

                        break;
                    case 'P':
                        AppendField(HeaderFooterRunKind.PageNumber, "{page}");
                        break;
                    case 'N':
                        AppendField(HeaderFooterRunKind.PageCount, "{pages}");
                        break;
                    case 'A':
                        builder.Append(NormalizeHeaderFooterFieldText(sheetName));
                        break;
                    case 'D':
                        builder.Append(NormalizeHeaderFooterFieldText(OfficeIMO.Internal.OfficeDateText.Format(GetHeaderFooterDateTime(options, ref headerFooterDateTime), options.Culture ?? CultureInfo.CurrentCulture, "d")));
                        break;
                    case 'T':
                        builder.Append(NormalizeHeaderFooterFieldText(OfficeIMO.Internal.OfficeDateText.Format(GetHeaderFooterDateTime(options, ref headerFooterDateTime), options.Culture ?? CultureInfo.CurrentCulture, "t")));
                        break;
                    case 'F':
                        builder.Append(NormalizeHeaderFooterFieldText(GetHeaderFooterFileName(workbookPath)));
                        break;
                    case 'Z':
                        builder.Append(NormalizeHeaderFooterFieldText(GetHeaderFooterDirectory(workbookPath)));
                        break;
                    case 'G':
                        break;
                    case 'B':
                        Format(style with { Bold = !style.Bold });
                        break;
                    case 'I':
                        Format(style with { Italic = !style.Italic });
                        break;
                    case 'U':
                        Format(style with { Underline = style.Underline == OfficeTextDecorationStyle.Single ? OfficeTextDecorationStyle.None : OfficeTextDecorationStyle.Single });
                        break;
                    case 'E':
                        Format(style with { Underline = style.Underline == OfficeTextDecorationStyle.Double ? OfficeTextDecorationStyle.None : OfficeTextDecorationStyle.Double });
                        break;
                    case 'S':
                        Format(style with { Strikethrough = !style.Strikethrough });
                        break;
                    case 'X':
                        Format(style with { Baseline = style.Baseline == OfficeTextBaseline.Superscript ? OfficeTextBaseline.Normal : OfficeTextBaseline.Superscript });
                        break;
                    case 'Y':
                        Format(style with { Baseline = style.Baseline == OfficeTextBaseline.Subscript ? OfficeTextBaseline.Normal : OfficeTextBaseline.Subscript });
                        break;
                    case 'K':
                        if (TryReadHeaderFooterColor(text, i + 1, out global::OfficeIMO.OfficeColor color, out int colorEndIndex)) {
                            Format(style with { Color = color });
                            i = colorEndIndex;
                        } else {
                            unsupportedFormatting = true;
                            i = SkipExcelHeaderFooterColorToken(text, i);
                        }

                        break;
                    case '"':
                        if (TryReadHeaderFooterQuotedToken(text, i, out string quotedToken, out int quotedEndIndex) &&
                            !string.IsNullOrWhiteSpace(quotedToken)) {
                            Format(WithFontToken(style, quotedToken));
                            i = quotedEndIndex;
                        } else {
                            unsupportedFormatting = true;
                            i = SkipExcelHeaderFooterQuotedToken(text, i);
                        }

                        break;
                    default:
                        if (char.IsDigit(token)) {
                            if (TryReadHeaderFooterFontSize(text, i, out double fontSize, out int fontSizeEndIndex)) {
                                Format(style with { FontSize = fontSize });
                                i = fontSizeEndIndex;
                            } else {
                                unsupportedFormatting = true;
                            }
                        } else {
                            builder.Append(token);
                        }
                        break;
                }
            }

            Flush();
            if (unsupportedFormatting) {
                AddWarning(
                    options,
                    sheetName,
                    "worksheet-header-footer-formatting",
                    $"Some Excel formatting in the {scope} {zone} section, such as a theme color, could not be read and was left out. The text and the page, sheet, date, time and file fields are kept.");
            }

            return TrimRuns(runs);
        }

        /// <summary>Removes the white space around the text of a section, and runs that only format white space there.</summary>
        private static IReadOnlyList<HeaderFooterRun> TrimRuns(List<HeaderFooterRun> runs) {
            while (runs.Count > 0 && string.IsNullOrWhiteSpace(runs[0].Text)) runs.RemoveAt(0);
            while (runs.Count > 0 && string.IsNullOrWhiteSpace(runs[runs.Count - 1].Text)) runs.RemoveAt(runs.Count - 1);
            if (runs.Count == 0) return runs;
            runs[0] = new HeaderFooterRun(runs[0].Kind, runs[0].Text.TrimStart(), runs[0].Style);
            int last = runs.Count - 1;
            runs[last] = new HeaderFooterRun(runs[last].Kind, runs[last].Text.TrimEnd(), runs[last].Style);
            return runs;
        }

        /// <summary>The one formatting of all text of a header or footer; null when it varies or a plain line cannot show it.</summary>
        private static HeaderFooterTextStyle? ResolveLineStyle(IReadOnlyList<HeaderFooterRun> runs) {
            HeaderFooterRun[] visible = runs.Where(run => !string.IsNullOrWhiteSpace(run.Text)).ToArray();
            return visible.Length > 0 && visible[0].Style.FitsLine && visible.All(run => run.Style == visible[0].Style) ? visible[0].Style : null;
        }

        private static string? PlainText(IReadOnlyList<HeaderFooterRun> runs) => runs.Count == 0 ? null : string.Concat(runs.Select(run => run.Text));

        private static void Append(PdfCore.PdfHeaderTextBuilder text, IReadOnlyList<HeaderFooterRun> runs, ExcelPdfExportOptions options) {
            foreach (HeaderFooterRun run in runs) {
                PdfCore.PdfTextRun styled = WithBodyFont(run.Style, options).CreateRun(run.Text);
                if (run.Kind == HeaderFooterRunKind.PageNumber) text.CurrentPage(styled);
                else if (run.Kind == HeaderFooterRunKind.PageCount) text.TotalPages(styled);
                else text.Run(styled);
            }
        }

        private static void Append(PdfCore.PdfFooterTextBuilder text, IReadOnlyList<HeaderFooterRun> runs, ExcelPdfExportOptions options) {
            foreach (HeaderFooterRun run in runs) {
                PdfCore.PdfTextRun styled = WithBodyFont(run.Style, options).CreateRun(run.Text);
                if (run.Kind == HeaderFooterRunKind.PageNumber) text.CurrentPage(styled);
                else if (run.Kind == HeaderFooterRunKind.PageCount) text.TotalPages(styled);
                else text.Run(styled);
            }
        }

        private static void ApplyHeaderFooterStyle(PdfCore.PdfHeaderBuilder header, HeaderFooterTextStyle style) {
            if (style.FontSize.HasValue) header.FontSize(OfficeLength.Points(style.FontSize.Value));
            if (style.Color.HasValue) header.Color(style.Color.Value);
            if (style.Font.HasValue) header.StandardFont(style.Font.Value);
            if (style.FontFamilyName != null) header.FontFamily(style.FontFamilyName);
        }

        private static void ApplyHeaderFooterStyle(PdfCore.PdfFooterBuilder footer, HeaderFooterTextStyle style) {
            if (style.FontSize.HasValue) footer.FontSize(OfficeLength.Points(style.FontSize.Value));
            if (style.Color.HasValue) footer.Color(style.Color.Value);
            if (style.Font.HasValue) footer.StandardFont(style.Font.Value);
            if (style.FontFamilyName != null) footer.FontFamily(style.FontFamilyName);
        }

        private static DateTime GetHeaderFooterDateTime(ExcelPdfExportOptions options, ref DateTime? dateTime) {
            if (!dateTime.HasValue) {
                dateTime = options.HeaderFooterDateTimeProvider != null
                    ? options.HeaderFooterDateTimeProvider()
                    : DateTime.Now;
            }

            return dateTime.Value;
        }

        private static string GetHeaderFooterFileName(string? workbookPath) {
            if (string.IsNullOrWhiteSpace(workbookPath)) {
                return "Workbook";
            }

            string fileName = Path.GetFileName(workbookPath!);
            return string.IsNullOrWhiteSpace(fileName) ? "Workbook" : fileName;
        }

        private static string GetHeaderFooterDirectory(string? workbookPath) {
            if (string.IsNullOrWhiteSpace(workbookPath)) {
                return string.Empty;
            }

            string? directory = Path.GetDirectoryName(Path.GetFullPath(workbookPath!));
            return directory ?? string.Empty;
        }

        private static string NormalizeHeaderFooterFieldText(string text) =>
            text.Replace('\u00A0', ' ').Replace('\u202F', ' ');

        private static bool TryReadHeaderFooterFontSize(string text, int startIndex, out double fontSize, out int endIndex) {
            fontSize = 0D;
            endIndex = startIndex;
            int index = startIndex;
            while (index < text.Length && char.IsDigit(text[index])) {
                index++;
            }

            if (index == startIndex) {
                return false;
            }

            string token = text.Substring(startIndex, index - startIndex);
            endIndex = index - 1;
            return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(token, NumberStyles.Integer, CultureInfo.InvariantCulture, out fontSize) && fontSize > 0D;
        }

        private static bool TryReadHeaderFooterColor(string text, int startIndex, out global::OfficeIMO.OfficeColor color, out int endIndex) {
            color = default;
            endIndex = startIndex;
            if (startIndex + 6 > text.Length) {
                return false;
            }

            for (int i = 0; i < 6; i++) {
                if (!IsHexDigit(text[startIndex + i])) {
                    return false;
                }
            }

            byte red = byte.Parse(text.Substring(startIndex, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            byte green = byte.Parse(text.Substring(startIndex + 2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            byte blue = byte.Parse(text.Substring(startIndex + 4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            color = global::OfficeIMO.OfficeColor.FromRgb(red, green, blue);
            endIndex = startIndex + 5;
            return true;
        }

        private static bool TryReadHeaderFooterQuotedToken(string text, int quoteIndex, out string value, out int endIndex) {
            value = string.Empty;
            endIndex = quoteIndex;
            int closingIndex = quoteIndex + 1;
            while (closingIndex < text.Length && text[closingIndex] != '"') {
                closingIndex++;
            }

            if (closingIndex >= text.Length) {
                return false;
            }

            value = text.Substring(quoteIndex + 1, closingIndex - quoteIndex - 1);
            endIndex = closingIndex;
            return true;
        }

        // A font reads "family,style". Excel writes "-" for the family when it is the body font of the workbook.
        private static HeaderFooterTextStyle WithFontToken(HeaderFooterTextStyle style, string token) {
            string[] parts = token.Split(new[] { ',' }, 2);
            string family = parts[0].Trim();
            style = style with { FontFamilyName = family.Length == 0 || family == "-" ? null : family };
            return parts.Length < 2 ? style : style with {
                Bold = parts[1].IndexOf("bold", StringComparison.OrdinalIgnoreCase) >= 0,
                Italic = parts[1].IndexOf("italic", StringComparison.OrdinalIgnoreCase) >= 0 ||
                         parts[1].IndexOf("oblique", StringComparison.OrdinalIgnoreCase) >= 0
            };
        }

        private static int SkipExcelHeaderFooterColorToken(string text, int index) {
            int skipped = 0;
            while (index + 1 < text.Length && skipped < 6 && IsHexDigit(text[index + 1])) {
                index++;
                skipped++;
            }

            return index;
        }

        private static int SkipExcelHeaderFooterQuotedToken(string text, int index) {
            while (index + 1 < text.Length) {
                index++;
                if (text[index] == '"') {
                    break;
                }
            }

            return index;
        }

        private static int SkipExcelHeaderFooterFontSizeToken(string text, int index) {
            while (index + 1 < text.Length && char.IsDigit(text[index + 1])) {
                index++;
            }

            return index;
        }

        private static bool IsHexDigit(char value) {
            return (value >= '0' && value <= '9') ||
                   (value >= 'a' && value <= 'f') ||
                   (value >= 'A' && value <= 'F');
        }

        /// <summary>Gives header or footer text the workbook body font and its size where the text states none.</summary>
        private static HeaderFooterTextStyle WithBodyFont(HeaderFooterTextStyle style, ExcelPdfExportOptions options) =>
            options.PdfOptions?.PageSetup.Header.FontFamily != null || options.PdfOptions?.PageSetup.Footer.FontFamily != null
                ? style
                : style with { FontSize = style.FontSize ?? options.RunningLineFontSize, FontFamilyName = style.FontFamilyName ?? options.RunningLineFontFamily };

        /// <summary>The style of a line whose text is formatted piece by piece. Its size sets the least distance between lines, so it scales as well.</summary>
        private static HeaderFooterTextStyle MixedLineStyle(bool header, double scale, ExcelPdfExportOptions options) {
            HeaderFooterTextStyle style = WithBodyFont(new HeaderFooterTextStyle(), options);
            return scale == 1D ? style : style with { FontSize = (style.FontSize ?? GetDefaultLineSize(header, options)) * scale };
        }

        private static double GetDefaultLineSize(bool header, ExcelPdfExportOptions options) {
            PdfCore.PdfPageSetup? defaults = options.PdfOptions?.PageSetup;
            return (header ? defaults?.Header.FontSize : defaults?.Footer.FontSize)?.ToPoints() ?? DefaultHeaderFooterFontSize;
        }

        private static double GetHeaderFooterMarginPoints(ExcelSheetPageSetup? pageSetup, bool header) {
            double inches = header ? pageSetup?.Margins?.HeaderDistance.ToInches() ?? ExcelNormalHeaderFooterMarginInches : pageSetup?.Margins?.FooterDistance.ToInches() ?? ExcelNormalHeaderFooterMarginInches;
            if (double.IsNaN(inches) || double.IsInfinity(inches) || inches < 0D) inches = ExcelNormalHeaderFooterMarginInches;
            return inches * 72D;
        }

        /// <summary>
        /// Gives the sections their printed size and places their lines as Excel does: header text starts, and footer text ends, at
        /// the same height in all three sections, and each line is as high as its own text. Returns the distance from the header
        /// or footer margin to the shared baseline.
        /// </summary>
        private static double PlaceSections(ref HeaderFooterZones? zones, ref HeaderFooterZones? firstZones, ref HeaderFooterZones? evenZones,
            bool header, double scale, ExcelPdfExportOptions options) {
            double defaultSize = GetDefaultLineSize(header, options);
            double lineSize = MixedLineStyle(header, scale, options).FontSize ?? defaultSize;
            double Size(HeaderFooterTextStyle style) => (WithBodyFont(style, options).FontSize ?? defaultSize) * scale;

            List<HeaderFooterLine> Lines(IReadOnlyList<HeaderFooterRun> runs) {
                var lines = new List<HeaderFooterLine> { new() };
                foreach (HeaderFooterRun run in runs) {
                    (double ascent, double descent) = ExcelDefaultCellSizes.GetLineOutline(WithBodyFont(run.Style, options).FontFamilyName ?? options.WorkbookFontFamily);
                    double size = Size(run.Style);
                    string[] parts = run.Text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
                    for (int index = 0; index < parts.Length; index++) {
                        HeaderFooterLine line = lines[lines.Count - 1];
                        line.Add(new HeaderFooterRun(run.Kind, index < parts.Length - 1 ? parts[index] + "\n" : parts[index], run.Style), parts[index],
                            PdfCore.PdfWriter.EffectiveRichFontSize(size, run.Style.Baseline), ascent * size, descent * size);
                        if (index < parts.Length - 1) lines.Add(new());
                    }
                }
                return lines;
            }

            double Extent(HeaderFooterZones item) => new[] { item.Left, item.Center, item.Right }.Where(runs => runs.Count > 0).Select(Lines)
                .Select(lines => header ? lines[0].Ascent : lines[lines.Count - 1].Descent).DefaultIfEmpty(0D).Max();
            double tallest = new[] { zones, firstZones, evenZones }.Where(HasAnyText).Select(item => Extent(item!)).DefaultIfEmpty(0D).Max();
            if (tallest <= 0D) tallest = (header ? 0.95D : 0.27D) * (options.RunningLineFontSize ?? defaultSize) * scale;

            IReadOnlyList<HeaderFooterRun> Place(IReadOnlyList<HeaderFooterRun> runs) {
                if (runs.Count == 0) return runs;
                List<HeaderFooterLine> lines = Lines(runs);
                // Heights above the shared baseline. The PDF sets the first header line and the last footer line there, 1.2 font sizes apart from the next.
                double wanted = header ? tallest - lines[0].Ascent
                    : lines[lines.Count - 1].Descent - tallest + lines.Zip(lines.Skip(1), (line, next) => line.Descent + LineGap + next.Ascent).Sum();
                double Written(HeaderFooterLine line) => Math.Max(lineSize, line.LargestSize) * 1.2D;
                double written = header ? 0D : lines.Take(lines.Count - 1).Sum(Written);
                var placed = new List<HeaderFooterRun>();
                for (int index = 0; index < lines.Count; index++) {
                    if (index > 0) {
                        wanted -= lines[index - 1].Descent + LineGap + lines[index].Ascent;
                        written -= Written(lines[index - 1]);
                    }
                    double rise = Math.Abs(wanted - written) < 0.05D ? 0D : wanted - written;
                    placed.AddRange(lines[index].Runs.Select(run => new HeaderFooterRun(run.Kind, run.Text, run.Style with {
                        FontSize = scale == 1D ? run.Style.FontSize : Size(run.Style),
                        Rise = rise
                    })));
                }
                return lines.Count == 1 && scale == 1D && placed.All(run => run.Style.Rise == 0D) ? runs : placed;
            }

            HeaderFooterZones? PlaceAll(HeaderFooterZones? item) => HasAnyText(item) ? new HeaderFooterZones(Place(item!.Left), Place(item.Center), Place(item.Right)) : item;

            (zones, firstZones, evenZones) = (PlaceAll(zones), PlaceAll(firstZones), PlaceAll(evenZones));
            return tallest + (header ? HeaderTextGap : FooterTextGap);
        }

        /// <summary>One line of a header or footer section. A line without visible text is as high as its formatting.</summary>
        private sealed class HeaderFooterLine {
            private bool _visible;
            internal List<HeaderFooterRun> Runs { get; } = new();
            internal double Ascent { get; private set; }
            internal double Descent { get; private set; }
            /// <summary>The largest font size of the text the PDF writes, white space included.</summary>
            internal double LargestSize { get; private set; }

            internal void Add(HeaderFooterRun run, string text, double writtenSize, double ascent, double descent) {
                if (run.Text.Length > 0) Runs.Add(run);
                if (text.Length > 0) LargestSize = Math.Max(LargestSize, writtenSize);
                bool visible = !string.IsNullOrWhiteSpace(text);
                if (_visible && !visible) return;
                if (visible && !_visible) Ascent = Descent = 0D;
                _visible |= visible;
                Ascent = Math.Max(Ascent, ascent);
                Descent = Math.Max(Descent, descent);
            }
        }

        /// <summary>The space Excel leaves between two lines of a header or footer, in points.</summary>
        private const double LineGap = 1.05D;

        /// <summary>The space Excel leaves between the header margin and the header text, in points at every scale.</summary>
        private const double HeaderTextGap = 0.95D;

        /// <summary>The space Excel leaves between the footer text and the footer margin, in points at every scale.</summary>
        private const double FooterTextGap = 2.45D;

        /// <summary>
        /// The distance from the body edge to the footer baseline. A picture that needs more room than the text keeps its larger offset.
        /// </summary>
        private static double ResolveFooterLineOffset(double bodyMargin, double footerMargin, double textExtent, double? imageOffset) {
            double offset = Math.Max(bodyMargin - footerMargin - textExtent, imageOffset ?? 0D);
            return Math.Max(0D, Math.Min(bodyMargin - textExtent, offset));
        }

        /// <summary>Room left above a header baseline for the text's ascent, in points.</summary>
        private const double HeaderTextAllowance = 10D;

        /// <summary>
        /// The header line starts at the header margin and is as tall as its tallest picture or
        /// its text ascent; the pictures stand on its baseline beside the text.
        /// </summary>
        private static double ResolveHeaderLineOffset(double bodyMargin, double headerMargin, double textExtent, double tallestImage) {
            double offset = bodyMargin - headerMargin - Math.Max(textExtent, tallestImage);
            return Math.Max(0D, Math.Min(bodyMargin - textExtent, offset));
        }

        /// <summary>Font size of a header or footer line without explicit formatting, in points.</summary>
        private const double DefaultHeaderFooterFontSize = 9D;

        /// <summary>Room kept between a header or footer picture and the text beside it, in points.</summary>
        private const double HeaderFooterTextGap = 5D;

        /// <summary>Default distance of the running header and footer lines from the body, in points.</summary>
        private const double DefaultHeaderFooterOffset = 18D;

        /// <summary>
        /// Excel keeps header and footer pictures in the page margin. The running line hangs
        /// a picture from its baseline toward the body, so move the line out far enough for
        /// the picture to end before the sheet, and shrink a picture taller than the margin or
        /// wider than the page has room for beside it.
        /// </summary>
        /// <returns>The line offset to use, or null to keep the default.</returns>
        private static double? FitHeaderFooterImagesToMargin(PreparedHeaderFooterImages images, bool header, double margin, double pageWidth, OfficeInsets pageMargins,
            Func<OfficeAlignment, double> measureText, string sheetName, ExcelPdfExportOptions options) {
            const double gap = 2D;
            // Leave room for the text that shares the line: its ascent above a header
            // baseline, its descent below a footer baseline.
            double textAllowance = header ? 10D : 4D;
            double maximumHeight = Math.Max(4D, margin - textAllowance - gap);
            double tallest = 0D;
            bool scaled = false;
            bool narrowed = false;
            PreparedHeaderFooterImage? Fit(PreparedHeaderFooterImage? image, OfficeAlignment alignment, double takenWidth) {
                if (image == null) return null;
                if (image.HeightPoints > maximumHeight) {
                    double factor = maximumHeight / image.HeightPoints;
                    image = new PreparedHeaderFooterImage(image.Bytes, image.WidthPoints * factor, maximumHeight);
                    scaled = true;
                }

                double textWidth = measureText(alignment);
                double maximumWidth = pageWidth - takenWidth - (textWidth > 0D ? textWidth + HeaderFooterTextGap : 0D);
                if (image.WidthPoints > maximumWidth) {
                    if (maximumWidth < 4D) {
                        AddWarning(options, sheetName, "worksheet-header-footer-image",
                            $"A {(header ? "header" : "footer")} picture was left out because no room is left for it beside the text.", OfficeConversionLossKind.Omission);
                        return null;
                    }

                    image = new PreparedHeaderFooterImage(image.Bytes, maximumWidth, image.HeightPoints * maximumWidth / image.WidthPoints);
                    narrowed = true;
                }

                tallest = Math.Max(tallest, image.HeightPoints);
                return image;
            }

            // Each picture starts at, ends at or is centered between the side margins.
            double left = pageMargins.Left.ToPoints(), right = pageMargins.Right.ToPoints();
            if (header) {
                images.HeaderLeft = Fit(images.HeaderLeft, OfficeAlignment.Left, left);
                images.HeaderCenter = Fit(images.HeaderCenter, OfficeAlignment.Center, Math.Abs(left - right));
                images.HeaderRight = Fit(images.HeaderRight, OfficeAlignment.Right, right);
            } else {
                images.FooterLeft = Fit(images.FooterLeft, OfficeAlignment.Left, left);
                images.FooterCenter = Fit(images.FooterCenter, OfficeAlignment.Center, Math.Abs(left - right));
                images.FooterRight = Fit(images.FooterRight, OfficeAlignment.Right, right);
            }

            if (scaled) {
                AddWarning(options, sheetName, header ? "header-image" : "footer-image",
                    $"A {(header ? "header" : "footer")} picture is taller than the page margin and was scaled down to fit it instead of covering the sheet.");
            }

            if (narrowed) {
                AddWarning(options, sheetName, header ? "header-image" : "footer-image",
                    $"A {(header ? "header" : "footer")} picture is wider than the room it has on the page and was scaled down to fit it.");
            }

            if (tallest + gap <= DefaultHeaderFooterOffset) return null;
            return Math.Min(tallest + gap, Math.Max(0D, margin - textAllowance));
        }

        private sealed class PreparedHeaderFooterImages {
            internal PreparedHeaderFooterImage? HeaderLeft { get; set; }
            internal PreparedHeaderFooterImage? HeaderCenter { get; set; }
            internal PreparedHeaderFooterImage? HeaderRight { get; set; }
            internal PreparedHeaderFooterImage? FooterLeft { get; set; }
            internal PreparedHeaderFooterImage? FooterCenter { get; set; }
            internal PreparedHeaderFooterImage? FooterRight { get; set; }

            internal bool HasHeaderImages => HeaderLeft != null || HeaderCenter != null || HeaderRight != null;
            internal bool HasFooterImages => FooterLeft != null || FooterCenter != null || FooterRight != null;
        }

        private sealed class PreparedHeaderFooterImage {
            internal PreparedHeaderFooterImage(byte[] bytes, double widthPoints, double heightPoints) {
                Bytes = bytes;
                WidthPoints = widthPoints;
                HeightPoints = heightPoints;
            }

            internal byte[] Bytes { get; }
            internal double WidthPoints { get; }
            internal double HeightPoints { get; }
        }

    }
}
