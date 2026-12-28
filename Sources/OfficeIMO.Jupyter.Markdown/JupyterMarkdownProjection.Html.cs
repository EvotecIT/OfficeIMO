using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;

namespace OfficeIMO.Jupyter.Markdown;

internal sealed partial class JupyterMarkdownProjection {
    private static readonly Regex OmittedElement = new("<(?:(?<frame>iframe|object|embed|canvas)|(?<script>script)|video|audio)[\\s>/]",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    // What an object without a textual form shows for itself, such as <IPython.core.display.HTML object>.
    private static readonly Regex ObjectName = new("^\\s*<[^<>]+>\\s*$", RegexOptions.CultureInvariant);

    private static readonly Regex NamespaceDeclaration = new("\\sxmlns\\s*=", RegexOptions.CultureInvariant);
    // Their content is text, whatever it looks like.
    private static readonly string[] RawTextElements = { "script", "style", "textarea", "title", "iframe", "xmp", "noframes", "noembed" };

    private static bool ContainsHtml(MarkdownDocument document) => document.Descendants()
        .Any(static node => node is HtmlRawBlock or HtmlCommentBlock or HtmlRawInline);

    /// <summary>
    /// HTML that draws itself with a script shows next to nothing here, so another saved representation says more. A page with
    /// a script beside its content is still used when the only alternative is the name of the object.
    /// </summary>
    private static bool NeedsScript(string html, IReadOnlyDictionary<string, JsonElement> data) {
        if (html.IndexOf("<table", StringComparison.OrdinalIgnoreCase) >= 0) return false;
        bool script = false;
        foreach (Match element in OmittedElement.Matches(html)) {
            if (element.Groups["frame"].Success) return true;
            script |= element.Groups["script"].Success;
        }
        if (!script) return false;
        return data.Keys.Any(IsInteractive) || data.TryGetValue("text/plain", out JsonElement plain)
            && !(TryReadMultiline(plain, 1024, out string text) && ObjectName.IsMatch(text));
    }

    /// <summary>
    /// Reads HTML through the shared inert importer, which keeps text, structure, web links and the images that
    /// <paramref name="images"/> resolves. Returns <see langword="false"/> when the HTML exceeds a limit or shows nothing.
    /// </summary>
    /// <param name="html">Untrusted HTML.</param>
    /// <param name="images">Resolves the image sources.</param>
    /// <param name="location">Location for diagnostics.</param>
    /// <param name="authored">The HTML is content of a cell. Then it may be empty, and math written by the Markdown renderer is read back.</param>
    private bool TryAddHtml(string html, CellImages images, string location, bool authored) {
        HtmlLoadOptions settings = HtmlLoadOptions.UntrustedDefaults;
        settings.IncludeNormalizedHtml = false;
        settings.Limits.MaxInputCharacters = authored ? MaxCellTextCharacters : MaxHtmlOutputCharacters;
        settings.Limits.MaxHtmlNodes = 30_000;
        settings.Limits.MaxHtmlDepth = 64;
        // Every reference reaches the resolver, which reports the ones it refuses. Nothing is loaded.
        HtmlUrlPolicy resources = HtmlUrlPolicy.CreateEmbeddedResourceProfile();
        resources.AllowProtocolRelativeUrls = true;
        foreach (string scheme in new[] { "attachment", "http", "https" }) resources.AllowedUrlSchemes.Add(scheme);
        resources.ResolvedUrlTransform = images.Resolve;
        settings.ResourceUrlPolicy = resources;
        var export = new HtmlMarkdownExportOptions {
            RemoveScriptsAndStyles = true,
            UnknownBlockHandling = MarkdownHtmlUnknownTagHandling.Bypass,
            UnknownInlineHandling = MarkdownHtmlUnknownTagHandling.Bypass,
            UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile(),
            ResourceUrlPolicy = resources,
            MaxInputCharacters = settings.Limits.MaxInputCharacters,
            MaxTableExpandedColumns = 256
        };
        if (authored) {
            export.ElementBlockConverters.Add(new MarkdownHtmlBlockConverter("notebook-math", "Notebook math",
                static context => ReadMath(context.Element) is { IsDisplay: true } math
                    ? new IMarkdownBlock[] { DisplayMath(math.Source) } : null));
            export.InlineElementConverters.Add(new MarkdownHtmlInlineConverter("notebook-math", "Notebook math",
                static context => ReadMath(context.Element) is { } math ? new IMarkdownInline[] { InlineMath(math) } : null));
        } else {
            // scikit-learn saves the text of an estimator with a note to run the cell again, and a diagram that needs its styles.
            export.ExcludeSelectors.Add(".sk-text-repr-fallback > b");
            export.ExcludeSelectors.Add(".sk-container");
        }
        try {
            HtmlConversionDocument source = HtmlConversionDocument.Parse(EmbedDrawings(html), settings, _cancellationToken);
            OfficeConversionReport report = null!;
            export.OnReport = value => report = value;
            using MarkdownDocument converted = source.ToMarkdown(export, _cancellationToken);
            if (!authored && string.IsNullOrWhiteSpace(converted.ToMarkdown())) return false;
            foreach (OfficeDiagnostic diagnostic in report.Diagnostics) {
                _diagnostics.Add(new OfficeDiagnostic(diagnostic.Code, diagnostic.Severity, diagnostic.Message,
                    location, diagnostic.Format, diagnostic.LossKind));
            }
            if (OmittedElement.IsMatch(html)) {
                AddUnsupported("notebook-html-active-content", location, "Scripts, frames, media players and embedded objects in the HTML were left out.");
            }
            _blocks.AddRange(converted.Blocks);
            return true;
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Html) {
            return false;
        }
    }

    // The importer reads pictures from sources, so a drawing written into the HTML becomes one. The resolver checks it like any other.
    private static string EmbedDrawings(string html) {
        if (html.IndexOf("<svg", StringComparison.OrdinalIgnoreCase) < 0) return html;
        var result = new StringBuilder(html.Length);
        int copied = 0, start = 0, openEnd = 0, depth = 0;
        for (int index = html.IndexOf('<'); index >= 0; index = html.IndexOf('<', index)) {
            int end = MarkupEnd(html, index);
            if (end < 0) break;
            if (IsTag(html, index, "<svg")) {
                if (html[end - 2] != '/' && depth++ == 0) (start, openEnd) = (index, end);
            } else if (depth > 0 && IsTag(html, index, "</svg") && --depth == 0) {
                string drawing = html.Substring(start, end - start);
                if (!NamespaceDeclaration.IsMatch(drawing.Substring(0, openEnd - start))) drawing = drawing.Insert(4, " xmlns=\"http://www.w3.org/2000/svg\"");
                result.Append(html, copied, start - copied).Append("<img src=\"data:image/svg+xml;base64,")
                    .Append(Convert.ToBase64String(Encoding.UTF8.GetBytes(drawing))).Append("\">");
                copied = end;
            } else if (depth == 0 && Array.Find(RawTextElements, name => IsTag(html, index, "<" + name)) is { } rawText) {
                end = html.IndexOf("</" + rawText, end, StringComparison.OrdinalIgnoreCase);
                if (end < 0) break;
            }
            index = end;
        }
        return copied == 0 ? html : result.Append(html, copied, html.Length - copied).ToString();
    }

    private static bool IsTag(string html, int index, string tag) =>
        string.Compare(html, index, tag, 0, tag.Length, StringComparison.OrdinalIgnoreCase) == 0
        && index + tag.Length < html.Length && html[index + tag.Length] is ' ' or '\t' or '\r' or '\n' or '\f' or '/' or '>';

    // Returns the position after the tag, comment or character data that starts here, or -1 when it doesn't end.
    private static int MarkupEnd(string html, int start) {
        int next = start + 1;
        if (next == html.Length) return -1;
        if (string.CompareOrdinal(html, start, "<!--", 0, 4) == 0) return After("-->", start + 4);
        if (string.CompareOrdinal(html, start, "<![CDATA[", 0, 9) == 0) return After("]]>", start + 9);
        // A sign in the text.
        if (!char.IsLetter(html[next]) && html[next] is not ('/' or '!' or '?')) return next;
        char previous = ' ';
        for (int index = next; index < html.Length; index++) {
            char character = html[index];
            if (character == '>') return index + 1;
            if (character is '"' or '\'' && previous == '=') {
                index = html.IndexOf(character, index + 1);
                if (index < 0) return -1;
            }
            if (!char.IsWhiteSpace(character)) previous = character;
        }
        return -1;

        int After(string terminator, int from) {
            int end = html.IndexOf(terminator, from, StringComparison.Ordinal);
            return end < 0 ? -1 : end + terminator.Length;
        }
    }

    // The Markdown renderer writes math as an element of the class "math" with TeX delimiters around the source, which an environment doesn't need.
    private static MathInline? ReadMath(OfficeIMO.Html.Dom.HtmlElement element) {
        if (!element.ClassList.Contains("math")) return null;
        string text = element.TextContent.Trim();
        if (text.StartsWith("\\begin{", StringComparison.Ordinal)) return new MathInline(text, isDisplay: true);
        if (text.Length < 4 || text[0] != '\\') return null;
        string source = text.Substring(2, text.Length - 4);
        return text[1] switch {
            '[' when text.EndsWith("\\]", StringComparison.Ordinal) => new MathInline(source, isDisplay: true),
            '(' when text.EndsWith("\\)", StringComparison.Ordinal) => new MathInline(source, isDisplay: false),
            _ => null
        };
    }

    /// <summary>A display formula, without the blank lines that would end it in Markdown.</summary>
    private static MathBlock DisplayMath(string source) {
        source = string.Join("\n", source.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n').Where(static line => line.Trim().Length > 0));
        return new MathBlock(source) { IsEnvironment = MathBlock.IsDisplayEnvironment(source) };
    }

    /// <summary>
    /// A formula beside text, on one line because Markdown could take the next one for a list or a heading. Inside dollar signs, a display
    /// environment becomes the one that TeX uses there.
    /// </summary>
    private static MathInline InlineMath(MathInline math) {
        string source = math.Source.Replace("\r\n", "\n").Replace('\r', '\n');
        bool environment = MathBlock.IsDisplayEnvironment(source.Trim());
        source = string.Join(" ", source.Split('\n').Select(MathBlock.RemoveComment).Where(static line => line.Trim().Length > 0));
        // Only an environment is trimmed: the last space of a formula may belong to the command before it, as in "\ ".
        if (environment) source = source.Trim();
        if (environment && MathBlock.StartsDisplayEnvironment(source, 0, out string name)) {
            string body = source.Substring(name.Length + 8, source.Length - 2 * name.Length - 14);
            string? inner = name.TrimEnd('*') switch {
                "equation" or "displaymath" or "math" => string.Empty,
                "align" or "flalign" => "aligned",
                "alignat" => "alignedat",
                "gather" => "gathered",
                _ => null
            };
            if (inner != null) source = inner.Length == 0 ? body : "\\begin{" + inner + "}" + body + "\\end{" + inner + "}";
        }
        return new MathInline(source, math.IsDisplay);
    }
}
