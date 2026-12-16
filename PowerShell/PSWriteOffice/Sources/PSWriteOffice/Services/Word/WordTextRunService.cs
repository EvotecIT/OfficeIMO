using System.Globalization;
using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services;
using PSWriteOffice.Services.Text;

namespace PSWriteOffice.Services.Word;

internal static class WordTextRunService
{
    internal static void ApplyRuns(WordParagraph paragraph, object[] runs)
        => ApplyRuns(paragraph, OfficeTextRunParser.ParseMany(runs));

    internal static void ApplyRuns(WordParagraph paragraph, OfficeTextRunSpec[] runs)
    {
        foreach (var run in runs)
        {
            ApplyRun(paragraph, run);
        }
    }

    private static void ApplyRun(WordParagraph paragraph, OfficeTextRunSpec spec)
    {
        if (spec.IsLineBreak)
        {
            paragraph.AddBreak();
            return;
        }

        var text = spec.IsTab ? "\t" : spec.Text;
        var underline = ResolveUnderline(spec.Underline, spec.UnderlineStyle);
        if (!string.IsNullOrWhiteSpace(spec.LinkUri) || !string.IsNullOrWhiteSpace(spec.LinkDestinationName))
        {
            AddHyperlink(paragraph, text, spec);
            ApplyHyperlinkStyle(paragraph.Hyperlink, spec, underline);
            return;
        }

        var run = paragraph.AddFormattedText(text, spec.Bold, spec.Italic, underline);
        ApplyAdditionalStyle(
            run,
            spec.Strike,
            spec.Color,
            spec.BackgroundColor,
            spec.FontSize,
            spec.FontName);
        ApplyBaseline(run, spec.Baseline);
    }

    private static void AddHyperlink(WordParagraph paragraph, string text, OfficeTextRunSpec spec)
    {
        if (!string.IsNullOrWhiteSpace(spec.LinkUri) && !string.IsNullOrWhiteSpace(spec.LinkDestinationName))
        {
            throw new PSArgumentException("A Word text run can target either LinkUri or LinkDestinationName, not both.", nameof(spec.LinkUri));
        }

        if (!string.IsNullOrWhiteSpace(spec.LinkDestinationName))
        {
            paragraph.AddBookmarkLink(text, spec.LinkDestinationName!, new WordHyperlinkOptions { ApplyStyle = true, Tooltip = spec.LinkContents ?? string.Empty });
            return;
        }

        if (!Uri.TryCreate(spec.LinkUri, UriKind.Absolute, out var uri))
        {
            throw new PSArgumentException("Provide an absolute URL such as https://example.org or mailto:user@example.org.", nameof(spec.LinkUri));
        }

        paragraph.AddHyperlink(text, uri, new WordHyperlinkOptions { ApplyStyle = true, Tooltip = spec.LinkContents ?? string.Empty });
    }

    private static void ApplyHyperlinkStyle(WordHyperlink? hyperlink, OfficeTextRunSpec spec, OfficeTextDecorationStyle? underline)
    {
        if (hyperlink == null) return;
        foreach (var run in hyperlink.Runs) {
            if (spec.Bold) run.Bold();
            if (spec.Italic) run.Italic();
            if (underline.HasValue) run.UnderlineStyle = underline;
            ApplyAdditionalStyle(run, spec.Strike, spec.Color, spec.BackgroundColor, spec.FontSize, spec.FontName);
            ApplyBaseline(run, spec.Baseline);
        }
    }

    private static void ApplyAdditionalStyle(WordParagraph run, bool strike, string? color, string? backgroundColor, double? fontSize, string? fontName)
    {
        if (strike)
        {
            run.Strikethrough();
        }

        var rgb = OfficeColorUtilities.ToRgbHex(color);
        if (!string.IsNullOrWhiteSpace(rgb))
        {
            run.Color(OfficeIMO.OfficeColor.Parse(rgb!));
        }

        ApplyBackground(run, backgroundColor);

        if (fontSize.HasValue)
        {
            run.FontSize = global::OfficeIMO.OfficeLength.Points(fontSize.Value);
        }

        if (!string.IsNullOrWhiteSpace(fontName))
        {
            run.FontFamily(fontName!);
        }
    }

    private static void ApplyBaseline(WordParagraph run, string? baseline)
    {
        var value = ResolveBaseline(baseline);
        if (value.HasValue)
        {
            run.Baseline = value;
        }
    }

    private static OfficeTextBaseline? ResolveBaseline(string? baseline)
    {
        if (string.IsNullOrWhiteSpace(baseline))
        {
            return null;
        }

        switch (OfficeTextRunParser.NormalizeKind(baseline))
        {
            case "normal":
            case "baseline":
                return null;
            case "superscript":
            case "super":
            case "sup":
                return OfficeTextBaseline.Superscript;
            case "subscript":
            case "sub":
                return OfficeTextBaseline.Subscript;
            default:
                throw new PSArgumentException($"Unsupported Word baseline '{baseline}'.", nameof(baseline));
        }
    }

    /// <summary>
    /// Applies a background colour: a colour from Word's highlight palette becomes a highlight, any other colour (theme
    /// roles included) becomes run shading, and null clears both.
    /// </summary>
    internal static void ApplyBackground(WordParagraph run, global::OfficeIMO.OfficeColor? backgroundColor)
    {
        if (!backgroundColor.HasValue) { run.Highlight = null; run.BackgroundColor = null; }
        else if (backgroundColor.Value.IsThemeRole) run.BackgroundColor = backgroundColor.Value;
        else ApplyBackground(run, backgroundColor.Value.ToString());
    }

    internal static void ApplyBackground(WordParagraph run, string? backgroundColor)
    {
        if (string.IsNullOrWhiteSpace(backgroundColor))
        {
            return;
        }

        var highlightName = ResolveHighlightName(backgroundColor);
        if (highlightName != null && OpenXmlValueParser.TryParse(highlightName, out WordHighlightColor highlight))
        {
            run.Highlight = highlight;
            return;
        }

        var rgb = OfficeColorUtilities.ToRgbHex(backgroundColor);
        if (!string.IsNullOrWhiteSpace(rgb))
        {
            run.BackgroundColor = OfficeIMO.OfficeColor.Parse(rgb!);
        }
    }

    private static string? ResolveHighlightName(string? backgroundColor)
    {
        if (string.IsNullOrWhiteSpace(backgroundColor))
        {
            return null;
        }

        if (OpenXmlValueParser.TryParse(backgroundColor, out WordHighlightColor direct))
        {
            return direct.ToString();
        }

        return OfficeColorUtilities.ToRgbHex(backgroundColor)?.ToUpperInvariant() switch
        {
            "000000" => nameof(WordHighlightColor.Black),
            "0000FF" => nameof(WordHighlightColor.Blue),
            "00FFFF" => nameof(WordHighlightColor.Cyan),
            "008000" => nameof(WordHighlightColor.Green),
            "FF00FF" => nameof(WordHighlightColor.Magenta),
            "FF0000" => nameof(WordHighlightColor.Red),
            "FFFF00" => nameof(WordHighlightColor.Yellow),
            "FFFFFF" => nameof(WordHighlightColor.White),
            "00008B" => nameof(WordHighlightColor.DarkBlue),
            "008B8B" => nameof(WordHighlightColor.DarkCyan),
            "006400" => nameof(WordHighlightColor.DarkGreen),
            "8B008B" => nameof(WordHighlightColor.DarkMagenta),
            "8B0000" => nameof(WordHighlightColor.DarkRed),
            "808000" => nameof(WordHighlightColor.DarkYellow),
            "A9A9A9" => nameof(WordHighlightColor.DarkGray),
            "D3D3D3" => nameof(WordHighlightColor.LightGray),
            _ => null,
        };
    }

    private static OfficeTextDecorationStyle? ResolveUnderline(bool underline, string? underlineStyle)
    {
        if (!underline)
        {
            return null;
        }

        if (string.IsNullOrWhiteSpace(underlineStyle))
        {
            return OfficeTextDecorationStyle.Single;
        }

        return OpenXmlValueParser.TryParse<OfficeTextDecorationStyle>(underlineStyle, out var parsed)
            ? parsed
            : throw new PSArgumentException($"Unsupported Word underline style '{underlineStyle}'.", nameof(underlineStyle));
    }
}
