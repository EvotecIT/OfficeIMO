using System.Text.RegularExpressions;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Dom;
using OfficeIMO.Html.Pdf;

internal sealed class UnsupportedReftest(string reason) : Exception(reason);

internal sealed class WptRenderer(string root) {
    private static readonly Uri Origin = new("https://wpt.invalid/");
    private static readonly Regex Keyframes = new(@"@(?:-webkit-)?keyframes\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.NonBacktracking);
    private static readonly string[] MarkupExtensions = [".html", ".htm", ".xht", ".xhtml"];

    internal async Task<IReadOnlyList<OfficeImageExportResult>> Render(WptTest test, string url, string? manifestPath = null) {
        Uri uri = new(Origin, url);
        bool blank = uri.AbsoluteUri == "about:blank";
        string path = blank ? "" : LocalPath(uri);
        if (!blank && !MarkupExtensions.Contains(Path.GetExtension(path), StringComparer.OrdinalIgnoreCase)) {
            throw new UnsupportedReftest($"Requires a non-HTML or server-generated document ({uri.AbsolutePath}).");
        }
        if (!blank && (File.Exists(path + ".headers") || File.Exists(Path.Combine(Path.GetDirectoryName(path)!, "__dir__.headers")))) {
            throw new UnsupportedReftest($"Requires HTTP response headers ({uri.AbsolutePath}).");
        }
        if (test.Metadata.TryGetProperty("viewport_size", out _) || test.Metadata.TryGetProperty("dpi", out _)) {
            throw new UnsupportedReftest("Declares a custom WPT viewport or DPI.");
        }
        if (!blank && manifestPath != null && LocalPath(new Uri(Origin, "/" + manifestPath)) != path) {
            throw new UnsupportedReftest("Requires a generated variant instead of its manifest source.");
        }

        var sourceOptions = new HtmlConversionDocumentOptions { BaseUri = blank ? Origin : uri };
        HtmlConversionDocument source = blank
            ? HtmlConversionDocument.Parse("<!doctype html>", sourceOptions)
            : HtmlConversionDocument.Load(RequireFile(path, uri.AbsolutePath), sourceOptions);
        // The HTML parser treats XML CDATA delimiters as literal style text.
        // Expose the enclosed CSS for XHTML tests and references alike.
        if (Path.GetExtension(path).ToLowerInvariant() is ".xht" or ".xhtml") {
            source = source.Edit(document => {
                foreach (HtmlElement style in document.Descendants().OfType<HtmlElement>()
                             .Where(element => element.LocalName == "style").ToArray()) {
                    string text = style.TextContent.Trim();
                    if (text.StartsWith("<![CDATA[", StringComparison.Ordinal)
                        && text.IndexOf("]]>", StringComparison.Ordinal) == text.Length - 3) {
                        style.TextContent = text[9..^3];
                    }
                }
            });
        }
        InspectSource(source, uri);
        if (source.BaseUri is Uri baseUri) LocalPath(baseUri);
        string? blocked = null;
        var urlPolicy = HtmlUrlPolicy.CreateWebResourceProfile();
        urlPolicy.AllowDataUrls = true;
        urlPolicy.AllowedUrlSchemes.Add("data");
        var options = new HtmlRenderOptions {
            ViewportWidth = test.Print ? 480 : 800,
            ViewportHeight = test.Print ? 288 : 600,
            PageSize = new OfficePageSize(OfficeLength.Inches(5), OfficeLength.Inches(3)),
            Margins = HtmlRenderMargins.All(test.Print ? 48 : 0),
            Scale = 1,
            BackgroundColor = OfficeColor.White,
            LossPolicy = OfficeLossPolicy.Report,
            UrlPolicy = urlPolicy,
            ResourceResolver = (request, _) => {
                try {
                    string local = RequireFile(LocalPath(request.Uri), request.Uri.AbsolutePath);
                    if (new FileInfo(local).Length > 10 * 1024 * 1024) {
                        throw new UnsupportedReftest($"Resource exceeds the 10 MiB limit ({request.Uri.AbsolutePath}).");
                    }
                    string contentType = ContentType(local);
                    byte[] bytes = File.ReadAllBytes(local);
                    if (contentType == "text/css" && Keyframes.IsMatch(System.Text.Encoding.UTF8.GetString(bytes))) {
                        throw new UnsupportedReftest($"Declares CSS keyframes ({request.Uri.AbsolutePath}).");
                    }
                    return Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(bytes, contentType));
                } catch (UnsupportedReftest exception) {
                    Interlocked.CompareExchange(ref blocked, exception.Message, null);
                    return Task.FromResult<HtmlResolvedResource?>(null);
                }
            },
        };
        options.UseBrowserUserAgentStyles();
        options.AdditionalStylesheets.Add("@font-face{font-family:Ahem;src:url(https://wpt.invalid/fonts/Ahem.ttf)}");
        var exportOptions = HtmlPdfExportOptions.ForImageExport(options);
        exportOptions.AutoFitWidePrintContent = false;
        var profile = test.Print ? HtmlRenderIntentProfile.PrintPaged : HtmlRenderIntentProfile.ScreenViewport;
        HtmlRenderResult result = await HtmlRenderEngine.ExecuteAsync(source,
            HtmlRenderRequest.Create(profile, HtmlRenderEncoder.Png, exportOptions));
        if (blocked != null) throw new UnsupportedReftest(blocked);
        HtmlDiagnostic? error = result.Diagnostics.FirstOrDefault(diagnostic => diagnostic.Severity == HtmlDiagnosticSeverity.Error);
        if (error != null) throw new InvalidDataException($"{error.Code}: {error.Message}");

        return result.ToImages();
    }

    private static void InspectSource(HtmlConversionDocument source, Uri uri) {
        foreach (HtmlElement element in source.Document.Descendants().OfType<HtmlElement>()) {
            string tag = element.LocalName;
            if (tag == "script" && (element.GetAttribute("type") ?? "").Trim().ToLowerInvariant() is
                    not ("application/json" or "application/ld+json" or "text/plain")
                || element.Attributes.Any(attribute => attribute.Name.StartsWith("on", StringComparison.OrdinalIgnoreCase))) {
                throw new UnsupportedReftest($"Requires script ({uri.AbsolutePath}).");
            }
            if (tag is "img" or "image" or "input" || tag == "link" && (element.GetAttribute("rel") ?? "")
                    .Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Contains("stylesheet", StringComparer.OrdinalIgnoreCase)) {
                string? address = element.GetAttribute("src") ?? element.GetAttribute("href") ?? element.GetAttribute("xlink:href");
                if (!string.IsNullOrWhiteSpace(address) && Uri.TryCreate(source.BaseUri ?? Origin, address, out Uri? resource)
                    && resource.Scheme != "data" && (resource.Scheme != Origin.Scheme || resource.Authority != Origin.Authority)) {
                    throw new UnsupportedReftest($"Requires a network or non-local resource ({resource.GetLeftPart(UriPartial.Path)}).");
                }
            }
            if (tag == "style" && Keyframes.IsMatch(element.TextContent)) {
                throw new UnsupportedReftest($"Declares CSS keyframes ({uri.AbsolutePath}).");
            }
            if (tag == "meta" && string.Equals(element.GetAttribute("name"), "flags", StringComparison.OrdinalIgnoreCase)
                && (element.GetAttribute("content") ?? "").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)
                    .Any(flag => flag is "interact" or "animated" or "userstyle" or "scroll" or "history" or "http")) {
                throw new UnsupportedReftest($"Requires browser state, animation, user input or HTTP ({uri.AbsolutePath}).");
            }
            if ((element.GetAttribute("class") ?? "").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)
                .Contains("reftest-wait", StringComparer.Ordinal)) {
                throw new UnsupportedReftest($"Requires the reftest-wait harness ({uri.AbsolutePath}).");
            }
            if (tag is "iframe" or "frame" or "frameset" or "object" or "embed" or "video" or "audio") {
                throw new UnsupportedReftest($"Requires a browser subdocument or media element ({uri.AbsolutePath}).");
            }
        }
    }

    private string LocalPath(Uri uri) {
        if (uri.Scheme != Origin.Scheme || uri.Authority != Origin.Authority || uri.UserInfo.Length != 0) {
            throw new UnsupportedReftest($"Requires network or a non-local URL ({uri.GetLeftPart(UriPartial.Path)}).");
        }
        string relative = Uri.UnescapeDataString(uri.AbsolutePath).TrimStart('/');
        string path = Path.GetFullPath(relative, root);
        string fromRoot = Path.GetRelativePath(root, path);
        if (Path.IsPathRooted(fromRoot) || fromRoot == ".." || fromRoot.StartsWith("../", StringComparison.Ordinal)) {
            throw new UnsupportedReftest("Resource path leaves the WPT checkout.");
        }
        return path;
    }

    private string RequireFile(string path, string address) {
        if (Path.GetFileName(path).Contains(".sub.", StringComparison.OrdinalIgnoreCase)) {
            throw new UnsupportedReftest($"Requires WPT server substitutions ({address}).");
        }
        for (string? item = path; item != null && item != root; item = Path.GetDirectoryName(item)) {
            if (Path.Exists(item) && (File.GetAttributes(item) & FileAttributes.ReparsePoint) != 0) {
                throw new UnsupportedReftest($"Symlink resource is outside the static input policy ({address}).");
            }
        }
        return File.Exists(path) ? path : throw new UnsupportedReftest($"Static file is unavailable ({address}).");
    }

    private static string ContentType(string path) => Path.GetExtension(path).ToLowerInvariant() switch {
        ".css" => "text/css",
        ".png" => "image/png",
        ".jpg" or ".jpeg" => "image/jpeg",
        ".gif" => "image/gif",
        ".svg" => "image/svg+xml",
        ".webp" => "image/webp",
        ".ttf" => "font/ttf",
        ".otf" => "font/otf",
        ".woff" => "font/woff",
        ".woff2" => "font/woff2",
        _ => "application/octet-stream"
    };
}
