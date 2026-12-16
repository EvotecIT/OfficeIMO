using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Preset text warps Word applies to WordArt text.</summary>
public enum WordTextWarp {
    /// <summary>The text follows a straight line.</summary>
    None,
    /// <summary>The text arches upward.</summary>
    ArchUp,
    /// <summary>The text arches downward.</summary>
    ArchDown,
    /// <summary>The text follows a circle.</summary>
    Circle,
    /// <summary>The text follows a wave.</summary>
    Wave,
    /// <summary>The text forms a chevron pointing up.</summary>
    Chevron,
    /// <summary>The text swells in the middle.</summary>
    Inflate,
    /// <summary>The text narrows in the middle.</summary>
    Deflate,
    /// <summary>The text slants upward.</summary>
    SlantUp,
    /// <summary>The text slants downward.</summary>
    SlantDown,
    /// <summary>The text forms a triangle.</summary>
    Triangle,
    /// <summary>The text follows a button outline.</summary>
    Button
}

/// <summary>Text effects for WordArt added with <see cref="WordParagraph.AddWordArt(string, WordArtOptions?)"/>.</summary>
public sealed class WordArtOptions {
    /// <summary>Gets or sets the colour that fills the letters. Null keeps the text colour.</summary>
    public OfficeColor? FillColor { get; set; } = OfficeColor.FromRgb(0x44, 0x72, 0xC4);
    /// <summary>Gets or sets the colour of the letter outline. Null draws no outline.</summary>
    public OfficeColor? OutlineColor { get; set; }
    /// <summary>Gets or sets the width of the letter outline.</summary>
    public OfficeLength OutlineWidth { get; set; } = OfficeLength.Points(0.75);
    /// <summary>Gets or sets whether the letters cast an outer shadow.</summary>
    public bool Shadow { get; set; }
    /// <summary>Gets or sets the shape the text follows.</summary>
    public WordTextWarp Warp { get; set; }
    /// <summary>Gets or sets the font size.</summary>
    public OfficeLength FontSize { get; set; } = OfficeLength.Points(36);
    /// <summary>Gets or sets the font family. Null keeps the document font.</summary>
    public string? FontFamily { get; set; }
    /// <summary>Gets or sets whether the text is bold.</summary>
    public bool Bold { get; set; } = true;
}

public sealed partial class WordTextBox {
    private static readonly string[] WarpTokens = {
        "textNoShape", "textArchUp", "textArchDown", "textCircle", "textWave1", "textChevron",
        "textInflate", "textDeflate", "textSlantUp", "textSlantDown", "textTriangle", "textButton"
    };

    /// <summary>Gets or sets the preset warp applied to the box text, as WordArt uses it.</summary>
    public WordTextWarp TextWarp {
        get {
            string? token = BodyPropertiesNode.Child(WordXml.A, "prstTxWarp").Attribute("prst");
            int index = token == null ? 0 : Array.IndexOf(WarpTokens, token);
            return index < 0 ? WordTextWarp.None : (WordTextWarp)index;
        }
        set {
            int index = (int)value;
            if (index < 0 || index >= WarpTokens.Length) throw new ArgumentOutOfRangeException(nameof(value));
            OfficeXmlNode body = EditBodyProperties();
            body.RemoveChildren(WordXml.A, "prstTxWarp");
            if (value != WordTextWarp.None) {
                OfficeXmlNode warp = body.CreateElement(WordXml.A, "prstTxWarp");
                warp.SetAttribute("prst", WarpTokens[index]);
                warp.Append(warp.CreateElement(WordXml.A, "avLst"));
                OfficeXmlNode first = default;
                foreach (OfficeXmlNode child in body.Children()) { first = child; break; }
                if (first.IsNone) body.Append(warp);
                else body.InsertBefore(warp, first);
            }
            MarkChanged();
        }
    }

    internal void ApplyWordArt(WordArtOptions options) {
        OfficeXmlNode properties = ShapePropertiesNode;
        if (properties.IsNone) throw new InvalidOperationException("Text box shape is not available.");
        properties.RemoveChildren(WordXml.A, "solidFill");
        properties.RemoveChildren(WordXml.A, "ln");
        AppendBoxChild(properties, WordXml.A, "noFill");
        AppendBoxChild(AppendBoxChild(properties, WordXml.A, "ln"), WordXml.A, "noFill");

        OfficeXmlNode body = EditBodyProperties();
        body.SetAttribute("wrap", "none");
        TextWarp = options.Warp;

        foreach (WordParagraph paragraph in Paragraphs) {
            paragraph.Alignment = OfficeAlignment.Center;
            foreach (OfficeXmlNode run in paragraph.ParagraphNode.WElements("r")) WriteWordArtRun(run, options);
        }
        MarkChanged();
    }

    private void WriteWordArtRun(OfficeXmlNode run, WordArtOptions options) {
        OfficeXmlNode properties = run.WChild("rPr");
        if (properties.IsNone) {
            properties = run.CreateElement(WordXml.W, "rPr");
            OfficeXmlNode first = default;
            foreach (OfficeXmlNode child in run.Children()) { first = child; break; }
            properties = first.IsNone ? run.Append(properties) : run.InsertBefore(properties, first);
        }
        var existing = new List<OfficeXmlNode>();
        foreach (OfficeXmlNode child in properties.Children()) existing.Add(child);
        foreach (OfficeXmlNode child in existing) child.Remove();
        if (options.FontFamily is string family) {
            OfficeXmlNode fonts = properties.Append(properties.CreateElement(WordXml.W, "rFonts"));
            foreach (string slot in new[] { "ascii", "hAnsi", "cs" }) fonts.SetAttribute(WordXml.W, slot, family);
        }
        if (options.Bold) properties.Append(properties.CreateElement(WordXml.W, "b"));
        string size = checked((int)Math.Round(options.FontSize.ToPoints() * 2D, MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture);
        properties.Append(properties.CreateElement(WordXml.W, "sz")).SetAttribute(WordXml.W, "val", size);
        properties.Append(properties.CreateElement(WordXml.W, "szCs")).SetAttribute(WordXml.W, "val", size);

        if (options.Shadow) {
            OfficeXmlNode shadow = AppendW14(properties, "shadow");
            SetW14(shadow, "blurRad", "38100");
            SetW14(shadow, "dist", "19050");
            SetW14(shadow, "dir", "2700000");
            SetW14(shadow, "sx", "100000");
            SetW14(shadow, "sy", "100000");
            SetW14(shadow, "kx", "0");
            SetW14(shadow, "ky", "0");
            SetW14(shadow, "algn", "tl");
            OfficeXmlNode color = AppendW14(shadow, "srgbClr");
            SetW14(color, "val", "000000");
            SetW14(AppendW14(color, "alpha"), "val", "60000");
        }
        if (options.OutlineColor is OfficeColor outline) {
            OfficeXmlNode line = AppendW14(properties, "textOutline");
            SetW14(line, "w", options.OutlineWidth.ToEmus().ToString(CultureInfo.InvariantCulture));
            SetW14(line, "cap", "flat");
            SetW14(line, "cmpd", "sng");
            SetW14(line, "algn", "ctr");
            WriteW14Fill(line, outline);
            SetW14(AppendW14(line, "prstDash"), "val", "solid");
            AppendW14(line, "round");
        }
        if (options.FillColor is OfficeColor fill) WriteW14Fill(AppendW14(properties, "textFill"), fill);
    }

    private void WriteW14Fill(OfficeXmlNode parent, OfficeColor color) {
        OfficeColor resolved = color.Resolve(_document.EffectiveCreationTheme);
        SetW14(AppendW14(AppendW14(parent, "solidFill"), "srgbClr"), "val", resolved.ToRgbHex());
    }

    private static OfficeXmlNode AppendW14(OfficeXmlNode parent, string name) =>
        parent.Append(parent.CreateElement(WordXml.W14, name, "w14"));

    private static void SetW14(OfficeXmlNode node, string name, string value) =>
        WordXmlNodes.SetAttribute(node, "w14", WordXml.W14, name, value);
}
