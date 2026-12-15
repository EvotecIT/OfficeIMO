using AngleSharp.Dom;
using System.Globalization;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private IElement CreateSectionElement(IDocument htmlDoc, WordSection section, int index, bool isFirstSection, string? pageName) {
            var element = CreateOutputElement(htmlDoc, "section");
            SetOutputAttribute(htmlDoc, element, "class", "word-section", "SectionMetadata:class");
            SetOutputAttribute(
                htmlDoc,
                element,
                "data-word-section",
                (index + 1).ToString(CultureInfo.InvariantCulture),
                "SectionMetadata:index");
            SetOutputAttribute(
                htmlDoc,
                element,
                "data-page-orientation",
                FormatOrientation(section.PageSetup.Orientation),
                "SectionMetadata:orientation");

            var pageSize = section.PageSetup.Size.PageSize;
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
            }
            if (pageName != null) {
                styles.Add("page:" + pageName);
            }
            IElement? pageBorders = CreatePageBorders(htmlDoc, section, top ?? 0, right, bottom ?? 0, left);
            if (pageBorders != null) {
                styles.Add("position:relative");
            }
            SetOutputAttribute(htmlDoc, element, "style", string.Join(";", styles), "SectionMetadata:style");
            if (pageBorders != null) {
                element.AppendChild(pageBorders);
            }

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
