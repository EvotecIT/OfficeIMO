using AngleSharp.Dom;
using System.Globalization;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>
        /// Creates the page box of a section that starts a page: its size, margins as padding and page borders.
        /// A later section asks the browser for a page break, on the page side Word starts it on.
        /// </summary>
        private IElement CreateSectionElement(IDocument htmlDoc, WordSection section, int index, bool isFirstSection, string? pageName, WordHtmlExportOptions options) {
            var element = CreateOutputElement(htmlDoc, "section");
            SetOutputAttribute(htmlDoc, element, "class", "word-section", "SectionMetadata:class");
            AppendSectionMetadata(htmlDoc, element, section, index, isFirstSection);

            var widthTwips = checked((uint?)(section.PageSetup.Size.Width?.ToTwips()));
            var heightTwips = checked((uint?)(section.PageSetup.Size.Height?.ToTwips()));
            var top = checked((int?)(section.PageSetup.Margins.Top?.ToTwips()));
            var right = checked((uint)(section.PageSetup.Margins.Right.GetValueOrDefault().ToTwips()));
            var bottom = checked((int?)(section.PageSetup.Margins.Bottom?.ToTwips()));
            var left = checked((uint)(section.PageSetup.Margins.Left.GetValueOrDefault().ToTwips()));

            // The page box: its width and height include the margins, which are its padding.
            List<string> styles = new() { "box-sizing:border-box", "margin:0 auto" };
            if (widthTwips != null) {
                styles.Add($"width:{FormatTwipsAsPixels(widthTwips.Value)}");
            }
            // A minimum, not a height: a section holding more than a page of content grows instead of
            // spilling over the next one.
            if (heightTwips != null) {
                styles.Add($"min-height:{FormatTwipsAsPixels(heightTwips.Value)}");
            }
            styles.Add($"padding:{FormatTwipsAsPixels(top ?? 0)} {FormatTwipsAsPixels(right)} {FormatTwipsAsPixels(bottom ?? 0)} {FormatTwipsAsPixels(left)}");
            if (!isFirstSection) {
                styles.Add("break-before:page");
                // Word starts an odd-page section on a recto and an even-page one on a verso, adding a blank
                // page when needed. Print asks for that side; a browser without it keeps the plain page break.
                WordSectionBreakType breakType = section.BreakType;
                if (breakType is WordSectionBreakType.OddPage or WordSectionBreakType.EvenPage) {
                    styles.Add(breakType == WordSectionBreakType.OddPage ? "break-before:recto" : "break-before:verso");
                    AddExportDiagnostic(options, "word-section-page-side-approximated",
                        "A section starts on an odd or even page. HTML asks for that page side when printed, but does not draw the blank page Word may insert before it.",
                        OfficeConversionLossKind.Approximation);
                }
            }
            if (pageName != null) {
                styles.Add("page:" + pageName);
            }
            IElement? pageBorders = CreatePageBorders(htmlDoc, section, top ?? 0, right, bottom ?? 0, left, options);
            if (pageBorders != null) {
                styles.Add("position:relative");
            }
            SetOutputAttribute(htmlDoc, element, "style", string.Join(";", styles), "SectionMetadata:style");
            if (pageBorders != null) {
                element.AppendChild(pageBorders);
            }

            return element;
        }

        /// <summary>
        /// Creates the block of a section that Word keeps on the current page (a continuous or next-column
        /// break). It carries the section's metadata and moves its text by any change of the left and right
        /// margins, which Word applies from the break; the rest of its page setup starts at the next page.
        /// </summary>
        private IElement CreateContinuedSectionElement(IDocument htmlDoc, WordSection section, int index, WordSection pageSection, WordHtmlExportOptions options) {
            var element = CreateOutputElement(htmlDoc, "section");
            SetOutputAttribute(htmlDoc, element, "class", "word-section word-section-continued", "SectionMetadata:class");
            AppendSectionMetadata(htmlDoc, element, section, index, isFirstSection: false);

            long leftShift = GetMarginTwips(section.PageSetup.Margins.Left) - GetMarginTwips(pageSection.PageSetup.Margins.Left);
            long rightShift = GetMarginTwips(section.PageSetup.Margins.Right) - GetMarginTwips(pageSection.PageSetup.Margins.Right);
            var styles = new List<string>();
            if (leftShift != 0) styles.Add("margin-left:" + FormatTwipsAsPixels(leftShift));
            if (rightShift != 0) styles.Add("margin-right:" + FormatTwipsAsPixels(rightShift));
            if (styles.Count > 0) {
                SetOutputAttribute(htmlDoc, element, "style", string.Join(";", styles), "SectionMetadata:style");
            }

            if (section.BreakType == WordSectionBreakType.NextColumn) {
                AddExportDiagnostic(options, "word-section-next-column-approximated",
                    "A section starts in the next column. HTML starts it below the content before it on the same page.",
                    OfficeConversionLossKind.Approximation);
            }
            if (GetMarginTwips(section.PageSetup.Margins.Top) != GetMarginTwips(pageSection.PageSetup.Margins.Top) ||
                GetMarginTwips(section.PageSetup.Margins.Bottom) != GetMarginTwips(pageSection.PageSetup.Margins.Bottom) ||
                !string.Equals(GetPageBordersXml(section), GetPageBordersXml(pageSection), StringComparison.Ordinal) ||
                (options.IncludeHeadersAndFooters && !SameRunningStories(section, pageSection))) {
                AddExportDiagnostic(options, "word-section-continued-page-setup-approximated",
                    "A section continues on the same page with other top or bottom margins, page borders, headers or footers. Word applies them from the next page; HTML keeps the page's own.",
                    OfficeConversionLossKind.Approximation);
            }
            return element;
        }

        /// <summary>
        /// Word keeps a continuous or next-column section on the current page, unless it is on other paper:
        /// a new page size or orientation starts on the next page.
        /// </summary>
        private static bool StartsNewPage(WordSection section, WordSection pageSection) =>
            section.BreakType is not (WordSectionBreakType.Continuous or WordSectionBreakType.NextColumn) ||
            !SamePageSize(section, pageSection) ||
            section.PageSetup.Orientation != pageSection.PageSetup.Orientation;

        private static void AppendSectionMetadata(IDocument htmlDoc, IElement element, WordSection section, int index, bool isFirstSection) {
            SetOutputAttribute(
                htmlDoc,
                element,
                "data-word-section",
                (index + 1).ToString(CultureInfo.InvariantCulture),
                "SectionMetadata:index");
            if (!isFirstSection && GetSectionStartToken(section.BreakType) is { } start) {
                SetOutputAttribute(htmlDoc, element, SectionStartAttribute, start, "SectionMetadata:start");
            }
            SetOutputAttribute(
                htmlDoc,
                element,
                "data-page-orientation",
                FormatOrientation(section.PageSetup.Orientation),
                "SectionMetadata:orientation");

            var pageSize = section.PageSetup.Size.PaperSize;
            if (pageSize != null) {
                SetOutputAttribute(
                    htmlDoc,
                    element,
                    "data-page-size",
                    pageSize.Value.ToString(),
                    "SectionMetadata:page-size");
            }

            var widthTwips = checked((uint?)(section.PageSetup.Size.Width?.ToTwips()));
            var heightTwips = checked((uint?)(section.PageSetup.Size.Height?.ToTwips()));
            if (widthTwips != null) {
                SetOutputAttribute(
                    htmlDoc,
                    element,
                    "data-page-width-twips",
                    widthTwips.Value.ToString(CultureInfo.InvariantCulture),
                    "SectionMetadata:page-width");
            }
            if (heightTwips != null) {
                SetOutputAttribute(
                    htmlDoc,
                    element,
                    "data-page-height-twips",
                    heightTwips.Value.ToString(CultureInfo.InvariantCulture),
                    "SectionMetadata:page-height");
            }

            var top = checked((int?)(section.PageSetup.Margins.Top?.ToTwips()));
            var right = checked((uint)(section.PageSetup.Margins.Right.GetValueOrDefault().ToTwips()));
            var bottom = checked((int?)(section.PageSetup.Margins.Bottom?.ToTwips()));
            var left = checked((uint)(section.PageSetup.Margins.Left.GetValueOrDefault().ToTwips()));
            SetTwipsAttribute(htmlDoc, element, "data-margin-top-twips", top, "SectionMetadata:margin-top");
            SetTwipsAttribute(htmlDoc, element, "data-margin-right-twips", right, "SectionMetadata:margin-right");
            SetTwipsAttribute(htmlDoc, element, "data-margin-bottom-twips", bottom, "SectionMetadata:margin-bottom");
            SetTwipsAttribute(htmlDoc, element, "data-margin-left-twips", left, "SectionMetadata:margin-left");
        }

        /// <summary>How a later section starts, when it is not Word's default next page.</summary>
        internal const string SectionStartAttribute = "data-section-start";

        private static string? GetSectionStartToken(WordSectionBreakType breakType) => breakType switch {
            WordSectionBreakType.Continuous => "continuous",
            WordSectionBreakType.NextColumn => "nextColumn",
            WordSectionBreakType.OddPage => "oddPage",
            WordSectionBreakType.EvenPage => "evenPage",
            _ => null
        };

        private static long GetMarginTwips(OfficeLength? margin) => margin is { } value ? checked((long)value.ToTwips()) : 0;

        private static string GetPageBordersXml(WordSection section) {
            OfficeXmlNode borders = WordSection.FindSectionChild(section.SectionNode, "pgBorders");
            return borders.IsNone ? string.Empty : borders.OuterXmlText();
        }

        // A first-page or even-page story counts only where that variant is shown.
        private static bool SameRunningStories(WordSection section, WordSection pageSection) {
            bool firstPage = section.PageSetup.DifferentFirstPage;
            bool evenPages = section.DocumentOddEvenSettingEnabled;
            if (firstPage != pageSection.PageSetup.DifferentFirstPage || evenPages != pageSection.DocumentOddEvenSettingEnabled) return false;
            if (!SameStory(section.ResolveDefaultHeader(), pageSection.ResolveDefaultHeader()) ||
                !SameStory(section.ResolveDefaultFooter(), pageSection.ResolveDefaultFooter())) return false;
            if (firstPage &&
                (!SameStory(section.ResolveFirstHeader(), pageSection.ResolveFirstHeader()) ||
                 !SameStory(section.ResolveFirstFooter(), pageSection.ResolveFirstFooter()))) return false;
            return !evenPages ||
                (SameStory(section.ResolveEvenHeader(), pageSection.ResolveEvenHeader()) &&
                 SameStory(section.ResolveEvenFooter(), pageSection.ResolveEvenFooter()));
        }

        private static bool SameStory(WordHeaderFooter? left, WordHeaderFooter? right) =>
            left is null ? right is null : right is not null && left.Node() == right.Node();

        // Word's gap between equal columns when the section does not give one: half an inch.
        private const int DefaultColumnGapTwips = 720;

        /// <summary>
        /// The columns a section's body is laid out in as HTML: their count, the one gap CSS columns share (the
        /// first gap for explicit Word columns), whether explicit columns differ in width or gap and whether a
        /// separator line is drawn. Throws when the section's column settings cannot be read.
        /// </summary>
        private static (int Count, long GapTwips, bool Uneven, bool Separator) ReadSectionColumns(WordSection section) {
            int count = section.ColumnCount ?? 1;
            IReadOnlyList<WordSectionColumn> definitions = section.ColumnDefinitions;
            OfficeLength? space = section.ColumnsSpace;
            bool separator = section.HasColumnSeparator;
            if (definitions.Count > 0) {
                count = definitions.Count;
            }

            long gapTwips = space is { } equalGap ? checked((long)equalGap.ToTwips()) : DefaultColumnGapTwips;
            bool uneven = false;
            if (definitions.Count > 0) {
                gapTwips = definitions[0].SpaceAfter is { } firstGap ? checked((long)firstGap.ToTwips()) : 0;
                for (int i = 1; i < definitions.Count; i++) {
                    // The last column's gap is never drawn.
                    bool gapDiffers = i < definitions.Count - 1 && definitions[i].SpaceAfter != definitions[0].SpaceAfter;
                    uneven |= definitions[i].Width != definitions[0].Width || gapDiffers;
                }
            }
            return (count, Math.Max(0, gapTwips), uneven, separator);
        }

        /// <summary>
        /// The width of one of <paramref name="count"/> equal columns sharing <paramref name="textWidth"/> with
        /// <paramref name="gap"/> between them, in the unit of its arguments, never below zero.
        /// </summary>
        private static double GetEqualColumnWidth(double textWidth, int count, double gap) {
            return Math.Max(0D, (textWidth - gap * (count - 1)) / count);
        }

        /// <summary>
        /// Creates the multi-column box for a section set in two or more columns, or null for one column.
        /// CSS columns share one width and one gap, so unequal Word columns keep their count and first gap
        /// and are reported as approximated. <paramref name="columnWidthTwips"/> is the width of one column
        /// as written.
        /// </summary>
        private static IElement? CreateSectionColumnsElement(IDocument htmlDoc, WordSection section, WordHtmlExportOptions options, out int columnWidthTwips) {
            columnWidthTwips = 0;
            (int Count, long GapTwips, bool Uneven, bool Separator) columns;
            try {
                columns = ReadSectionColumns(section);
            } catch (Exception exception) when (exception is FormatException or OverflowException or InvalidDataException) {
                AddExportDiagnostic(options, "word-section-columns-unreadable",
                    "A section's column settings could not be read, so its content is written in one column.",
                    OfficeConversionLossKind.Approximation);
                return null;
            }
            if (columns.Count < 2) {
                return null;
            }
            if (columns.Uneven) {
                AddExportDiagnostic(options, "word-section-columns-approximated",
                    "A section's columns have different widths or gaps; HTML columns share one width and gap, so they are written evenly.",
                    OfficeConversionLossKind.Approximation);
            }

            long gapTwips = columns.GapTwips;
            bool separator = columns.Separator;
            int count = columns.Count;
            columnWidthTwips = (int)GetEqualColumnWidth(GetTextColumnWidthTwips(section), count, gapTwips);

            var element = CreateOutputElement(htmlDoc, "div");
            SetOutputAttribute(htmlDoc, element, "class", "word-columns", "SectionColumns:class");
            var styles = new List<string> {
                "column-count:" + count.ToString(CultureInfo.InvariantCulture),
                "column-gap:" + FormatTwipsAsPixels(gapTwips),
            };
            if (separator) {
                styles.Add("column-rule:1px solid #000");
            }
            SetOutputAttribute(htmlDoc, element, "style", string.Join(";", styles), "SectionColumns:style");
            return element;
        }

        /// <summary>
        /// Fragmentation breaks apply to blocks, not to an inline line break, so a Word column break is an
        /// empty block that also ends the line.
        /// </summary>
        private static IElement CreateColumnBreakElement(IDocument htmlDoc) {
            var element = CreateOutputElement(htmlDoc, "span");
            SetOutputAttribute(htmlDoc, element, "class", "word-column-break", "RunBreak:column");
            SetOutputAttribute(htmlDoc, element, "style", "display:block;break-after:column", "RunBreak:column");
            return element;
        }

        private static void SetTwipsAttribute(IDocument owner, IElement element, string name, long? value, string source) {
            if (value != null) {
                SetOutputAttribute(owner, element, name, value.Value.ToString(CultureInfo.InvariantCulture), source);
            }
        }

        private static string FormatTwipsAsPixels(long twips) {
            return (twips / 15d).ToString("0.##", CultureInfo.InvariantCulture) + "px";
        }

        private static string FormatOrientation(OfficePageOrientation orientation) {
            return orientation == OfficePageOrientation.Landscape ? "Landscape" : "Portrait";
        }
    }
}
