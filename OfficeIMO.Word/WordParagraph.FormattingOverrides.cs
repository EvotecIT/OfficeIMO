using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordParagraph {
    /// <summary>Gets or sets directly authored page-break-before formatting. Null restores style inheritance; false overrides an enabled style.</summary>
    public bool? PageBreakBeforeOverride {
        get => ReadFormattingOverride("pageBreakBefore");
        set => WriteFormattingOverride("pageBreakBefore", value);
    }

    /// <summary>Gets or sets directly authored keep-with-next formatting. Null restores style inheritance; false overrides an enabled style.</summary>
    public bool? KeepWithNextOverride {
        get => ReadFormattingOverride("keepNext");
        set => WriteFormattingOverride("keepNext", value);
    }

    /// <summary>Gets or sets directly authored keep-lines-together formatting. Null restores style inheritance; false overrides an enabled style.</summary>
    public bool? KeepLinesTogetherOverride {
        get => ReadFormattingOverride("keepLines");
        set => WriteFormattingOverride("keepLines", value);
    }

    /// <summary>Gets or sets directly authored widow/orphan control. Null restores style inheritance; false disables the control.</summary>
    public bool? AvoidWidowAndOrphanOverride {
        get => ReadFormattingOverride("widowControl");
        set => WriteFormattingOverride("widowControl", value);
    }

    /// <summary>Gets or sets suppression of spacing between paragraphs of the same style. Null restores style inheritance.</summary>
    public bool? ContextualSpacing {
        get => ReadFormattingOverride("contextualSpacing");
        set => WriteFormattingOverride("contextualSpacing", value);
    }

    /// <summary>Gets or sets paragraph line-number suppression. Null restores style inheritance. This preserves the Word setting and does not enable line-number rendering in PDF.</summary>
    public bool? SuppressLineNumbers {
        get => ReadFormattingOverride("suppressLineNumbers");
        set => WriteFormattingOverride("suppressLineNumbers", value);
    }

    /// <summary>Gets or sets paragraph automatic-hyphenation suppression. Null restores style inheritance. Automatic Word hyphenation is not supplied by this property.</summary>
    public bool? SuppressAutoHyphens {
        get => ReadFormattingOverride("suppressAutoHyphens");
        set => WriteFormattingOverride("suppressAutoHyphens", value);
    }

    /// <summary>Gets or sets use of left/right indents as inside/outside indents. Null restores style inheritance. Fixed-layout exporters have their own mirrored-layout support limits.</summary>
    public bool? MirrorIndents {
        get => ReadFormattingOverride("mirrorIndents");
        set => WriteFormattingOverride("mirrorIndents", value);
    }

    /// <summary>Gets or sets the directly authored outline level: 0-8 for heading levels 1-9, 9 for body text, or null to inherit. Word uses the built-in heading level for Heading1-Heading9 styles regardless of this authored value.</summary>
    public int? OutlineLevel {
        get => WordXml.ParseInt32(ParagraphPropertiesNode.Child(W, "outlineLvl").Attribute(W, "val"));
        set {
            if (value is < 0 or > 9) throw new ArgumentOutOfRangeException(nameof(value), "Outline level must be between 0 and 9.");
            if (value.HasValue) {
                WordXmlEdits.ReplaceChild(EditParagraphProperties(), "outlineLvl", WPPrView.Order,
                    value.Value.ToString(CultureInfo.InvariantCulture));
            } else if (!ParagraphPropertiesNode.Child(W, "outlineLvl").IsNone) {
                EditParagraphProperties().RemoveChildren(W, "outlineLvl");
            }
        }
    }

    private bool? ReadFormattingOverride(string name) => ParagraphPropertiesNode.Child(W, name).OnOff();

    private void WriteFormattingOverride(string name, bool? value) {
        if (!value.HasValue && ParagraphPropertiesNode.Child(W, name).IsNone) return;

        OfficeXmlNode properties = EditParagraphProperties();
        properties.RemoveChildren(W, name);
        if (value.HasValue) {
            OfficeXmlNode element = properties.AddOrdered(W, name, WPPrView.Order);
            element.SetAttribute(W, "val", value.Value ? "true" : "false");
        }
    }
}
