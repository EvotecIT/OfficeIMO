namespace OfficeIMO.Markdown;

/// <summary>
/// Composes HTML fragments/documents from a MarkdownDocument with options.
/// </summary>
internal static class HtmlRenderer {
    internal static string Render(MarkdownDocument doc, MarkdownHtmlExportOptions options) =>
        ReadOutput(RenderOutput(doc, options), options);

    /// <summary>
    /// Renders the HTML into a builder that <see cref="ReadOutput"/> turns into text. The text is the largest
    /// allocation of a conversion, so a caller that reads it after its last use of the document lets a
    /// collection at that point drop the object tree instead of keeping it.
    /// </summary>
    internal static StringBuilder RenderOutput(MarkdownDocument doc, MarkdownHtmlExportOptions options) {
        OfficeHtmlDocumentOptions output = options.DocumentOutput;
        MarkdownHtmlParts parts = RenderParts(doc, options, out StringBuilder body);
        if (output.Shell == OfficeHtmlShell.Fragment && parts.Css.Length == 0 && parts.Head.Length == 0 && parts.Scripts.Length == 0) {
            return body;
        }

        bool document = output.Shell == OfficeHtmlShell.Document;
        var sb = new StringBuilder();
        if (document) {
            sb.Append("<!DOCTYPE html><html lang=\"").Append(HtmlTextEncoder.Encode(output.Language ?? "en", options))
                .Append("\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">");
            sb.Append("<title>").Append(HtmlTextEncoder.Encode(output.Title ?? doc.ResolveHtmlTitle(output.TitleFallback), options)).Append("</title>");
        }
        if (parts.Css.Length > 0) sb.Append("<style>\n").Append(parts.Css).Append("\n</style>");
        sb.Append(parts.Head);
        if (document) {
            sb.Append("</head><body");
            if (output.BodyClass.Length > 0) sb.Append(" class=\"").Append(HtmlTextEncoder.Encode(output.BodyClass, options)).Append('"');
            sb.Append('>');
        }
        sb.Append(body);
        ReturnBodyBuilder(body);
        if (parts.Scripts.Length > 0) sb.Append("<script>\n").Append(parts.Scripts).Append("\n</script>");
        if (document) sb.Append("</body></html>");
        return sb;
    }

    /// <summary>Reads the text of a rendered builder, which must not be used afterwards.</summary>
    internal static string ReadOutput(StringBuilder output, MarkdownHtmlExportOptions options) {
        string html = output.ToString();
        ReturnBodyBuilder(output);
        return ApplyNewLine(html, options.DocumentOutput.NewLine);
    }

    /// <summary>Renders only the content, without the styles and scripts, for a host page that already carries them.</summary>
    internal static string RenderBody(MarkdownDocument doc, MarkdownHtmlExportOptions options) {
        var (blocks, headings) = doc.GetBlocksAndHeadingSlugs(options.HeadingIdentifierStyle);
        var footnotes = options.GitHubFootnoteHtml ? HtmlFootnoteRenderState.Create(blocks) : null;
        var context = new MarkdownBodyRenderContext(doc, doc.Blocks, options, headings);
        using var _context = HtmlRenderContext.Push(options, footnotes, context);
        StringBuilder body = RenderBodyContent(context, MarkdownBodyRenderPlan.Create(context.Blocks, blocks));
        string html = body.ToString();
        ReturnBodyBuilder(body);
        return html;
    }

    // Most fragments carry no head links, scripts or styles, so their builders are created on first use.
    private struct LazyStringBuilder {
        private StringBuilder? _builder;

        internal StringBuilder Builder => _builder ??= new StringBuilder();

        public override string ToString() => _builder?.ToString() ?? string.Empty;
    }

    private static string ApplyNewLine(string html, string newLine) =>
        newLine == "\n" ? html : html.Replace("\r\n", "\n").Replace('\r', '\n').Replace("\n", newLine);

    internal static MarkdownHtmlParts RenderParts(MarkdownDocument doc, MarkdownHtmlExportOptions options) {
        MarkdownHtmlParts parts = RenderParts(doc, options, out StringBuilder body);
        parts.Body = body.ToString();
        ReturnBodyBuilder(body);
        return parts;
    }

    // The body stays in its builder, for the caller to read or append and then return.
    private static MarkdownHtmlParts RenderParts(MarkdownDocument doc, MarkdownHtmlExportOptions options, out StringBuilder body) {
        var (realizedBlocks, headingCatalog) = doc.GetBlocksAndHeadingSlugs(options.HeadingIdentifierStyle);
        var footnoteState = options.GitHubFootnoteHtml
            ? HtmlFootnoteRenderState.Create(realizedBlocks)
            : null;
        var context = new MarkdownBodyRenderContext(doc, doc.Blocks, options, headingCatalog);
        using var _ctx = HtmlRenderContext.Push(options, footnoteState, context);
        var css = BuildCss(options, out string? cssLinkTag, out string? cssToWrite, out string? extraHeadLinks);

        var plan = MarkdownBodyRenderPlan.Create(context.Blocks, realizedBlocks);
        body = RenderBodyContent(context, plan);

        var head = new LazyStringBuilder();
        if (!string.IsNullOrEmpty(cssLinkTag)) head.Builder.Append(cssLinkTag);
        if (!string.IsNullOrEmpty(extraHeadLinks)) head.Builder.Append(extraHeadLinks);

        var scripts = new LazyStringBuilder();
        if (options.ThemeToggle) scripts.Builder.Append(HtmlResources.ThemeToggleScript);
        if (options.CopyHeadingLinkOnClick) scripts.Builder.Append(HtmlResources.AnchorCopyScript);
        // ScrollSpy: include only if any TOC requests it
        try {
            if (plan.HasArrangedBlocks && RequiresScrollSpy(doc.Blocks)) {
                scripts.Builder.Append(HtmlResources.ScrollSpyScript);
            }
        } catch { /* best-effort */ }

        // Additional JS: link in head when Online; download+inline into scripts when Offline
        if (options.AssetMode == MarkdownAssetMode.Online) {
            foreach (var js in (options.AdditionalJsHrefsIfAny ?? Enumerable.Empty<string>()).Where(u => !string.IsNullOrWhiteSpace(u))) {
                head.Builder.Append($"<script src=\"{HtmlAttributeUrlEncoder.Encode(js, options)}\"></script>\n");
            }
        } else {
            foreach (var js in (options.AdditionalJsHrefsIfAny ?? Enumerable.Empty<string>()).Where(u => !string.IsNullOrWhiteSpace(u))) {
                var code = ResolveExternalText(js, options.ExternalTextResolver);
                if (!string.IsNullOrEmpty(code)) scripts.Builder.Append(code).Append('\n');
            }
        }

        var parts = new MarkdownHtmlParts();

        // Prism assets (manifest + optional emission)
        if (options.EnabledPrism is { } prism) {
            var assets = AssetFactory.PrismAssets(
                prism,
                options.AssetMode,
                options.CssScopeSelector,
                options.ExternalTextResolver);
            parts.Assets = System.Linq.Enumerable.ToArray(System.Linq.Enumerable.Concat(parts.Assets, assets));
            if (options.AssetOutputMode == MarkdownAssetOutputMode.Include) {
                foreach (var a in parts.Assets) {
                    if (a.Kind == MarkdownHtmlAssetKind.Css) {
                        if (!string.IsNullOrEmpty(a.Href)) {
                            var media = string.IsNullOrEmpty(a.Media) ? string.Empty : $" media=\"{HtmlTextEncoder.Encode(a.Media, options)}\"";
                            head.Builder.Append($"<link rel=\"stylesheet\" data-asset-id=\"{HtmlTextEncoder.Encode(a.Id, options)}\" href=\"{HtmlAttributeUrlEncoder.Encode(a.Href, options)}\"{media}>\n");
                        } else if (!string.IsNullOrEmpty(a.Inline)) {
                            if (cssToWrite != null) {
                                // When writing CSS to a file, ensure Prism inline CSS is included there too.
                                cssToWrite = (cssToWrite.Length > 0 ? cssToWrite + "\n" : string.Empty) + a.Inline;
                            } else {
                                css = (css?.Length > 0 ? (css + "\n") : (css ?? string.Empty)) + a.Inline;
                            }
                        }
                    } else {
                        if (!string.IsNullOrEmpty(a.Href)) head.Builder.Append($"<script data-asset-id=\"{HtmlTextEncoder.Encode(a.Id, options)}\" src=\"{HtmlAttributeUrlEncoder.Encode(a.Href, options)}\"></script>\n");
                        else if (!string.IsNullOrEmpty(a.Inline)) scripts.Builder.Append(a.Inline).Append('\n');
                    }
                }
            }
        }

        if (cssToWrite != null && options.DocumentOutput.StylesheetFile is { } stylesheet) stylesheet.Content = cssToWrite;

        // Capture final strings after optional asset emission.
        parts.Head = head.ToString();
        parts.Css = css ?? string.Empty;
        parts.Scripts = scripts.ToString();
        return parts;
    }

    private static bool RequiresScrollSpy(IReadOnlyList<IMarkdownBlock> blocks) {
        for (int i = 0; i < blocks.Count; i++) {
            if (blocks[i] is ITocPlaceholderMarkdownBlock toc && toc.RequiresScrollSpy()) {
                return true;
            }
        }

        return false;
    }

    // The body is written once into one builder: the optional article wrapper, theme toggle and
    // top anchor for back-to-top links, then the blocks.
    private static StringBuilder RenderBodyContent(MarkdownBodyRenderContext context, MarkdownBodyRenderPlan plan) {
        var options = context.Options;
        var body = RentBodyBuilder();
        bool wrapInArticle = !string.IsNullOrEmpty(options.ArticleClass);
        if (wrapInArticle) {
            body.Append("<article class=\"").Append(HtmlTextEncoder.Encode(options.ArticleClass, options)).Append("\">");
        }
        if (options.ThemeToggle) {
            const string toggle = "<button class=\"theme-toggle\" data-theme-toggle title=\"Toggle theme\" aria-label=\"Toggle theme\">🌓</button>";
            body.Append(toggle);
        }
        if (options.BackToTopLinks) {
            body.Append("<a id=\"top\"></a>");
        }
        AppendBody(body, context, plan);
        if (wrapInArticle) {
            body.Append("</article>");
        }
        return body;
    }

    // The body builder is kept for the next render on the thread, so a render allocates its output
    // string instead of growing a builder. A render nested inside another takes a builder of its own.
    private const int MaxRetainedBodyBuilderCapacity = 512 * 1024;
    [ThreadStatic] private static StringBuilder? t_bodyBuilder;

    private static StringBuilder RentBodyBuilder() {
        StringBuilder? builder = t_bodyBuilder;
        if (builder == null) {
            return new StringBuilder();
        }

        t_bodyBuilder = null;
        builder.Clear();
        return builder;
    }

    private static void ReturnBodyBuilder(StringBuilder builder) {
        if (builder.Capacity <= MaxRetainedBodyBuilderCapacity) {
            builder.Clear();
            t_bodyBuilder = builder;
        }
    }

    private static void AppendBody(StringBuilder sb, MarkdownBodyRenderContext context, MarkdownBodyRenderPlan plan) {
        var footnotes = plan.Footnotes;
        var sidebar = plan.Sidebar;

        if (sidebar != null) {
            var navHtml = sidebar.RenderHtml(context);
            var content = new StringBuilder();
            for (int i = 0; i < plan.RenderBlocks.Count; i++) {
                AppendBodyBlock(content, 0, plan.RenderBlocks[i], context);
            }
            if (footnotes.Count > 0) content.Append(BuildFootnotesSectionHtml(footnotes, context));
            sb.Append(sidebar.WrapSidebarLayoutHtml(navHtml, content.ToString()));
            return;
        }

        // Output written before the first block (the article wrapper) is not a preceding block.
        int bodyStart = sb.Length;
        for (int i = 0; i < plan.RenderBlocks.Count; i++) {
            AppendBodyBlock(sb, bodyStart, plan.RenderBlocks[i], context);
        }
        if (footnotes.Count > 0) sb.Append(BuildFootnotesSectionHtml(footnotes, context));
    }

    private static void AppendBodyBlock(StringBuilder builder, int bodyStart, IMarkdownBlock block, MarkdownBodyRenderContext context) {
        if (block is HtmlRawBlock { IsParsedBlock: true } && builder.Length > bodyStart && builder[builder.Length - 1] != '\n') {
            builder.Append('\n');
        }
        MarkdownBlockRenderDispatcher.AppendHtml(builder, block, context);
    }

    private static string RenderBodyBlock(IMarkdownBlock block, MarkdownBodyRenderContext context) {
        return MarkdownBlockRenderDispatcher.RenderHtml(block, context);
    }

    private static string BuildFootnotesSectionHtml(IReadOnlyList<IFootnoteSectionMarkdownBlock> footnotes, MarkdownBodyRenderContext context) {
        var options = context.Options;
        if (footnotes == null || footnotes.Count == 0) return string.Empty;

        var typedFootnotes = footnotes.OfType<FootnoteDefinitionBlock>().ToList();
        var overridden = options.FootnoteSectionHtmlRenderer?.Invoke(typedFootnotes, options);
        if (overridden != null) {
            return overridden;
        }

        if (options.GitHubFootnoteHtml && HtmlRenderContext.Footnotes != null) {
            return BuildGitHubFootnotesSectionHtml(typedFootnotes, context, HtmlRenderContext.Footnotes);
        }

        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var sb = new StringBuilder();
        sb.Append("<section class=\"footnotes\"><hr /><ol>");

        for (int i = 0; i < footnotes.Count; i++) {
            var fn = footnotes[i];
            if (fn == null) continue;

            var label = fn.FootnoteLabel ?? string.Empty;
            if (label.Length == 0) continue;
            if (!seen.Add(label)) continue;
            sb.Append(fn.RenderFootnoteSectionItemHtml());
        }

        sb.Append("</ol></section>");
        return sb.ToString();
    }

    private static string BuildGitHubFootnotesSectionHtml(
        IReadOnlyList<FootnoteDefinitionBlock> footnotes,
        MarkdownBodyRenderContext context,
        HtmlFootnoteRenderState state) {
        if (footnotes == null || footnotes.Count == 0 || state.OrderedReferencedLabels.Count == 0) {
            return string.Empty;
        }

        var sb = new StringBuilder();
        sb.Append("<section class=\"footnotes\" data-footnotes><ol>");

        for (int i = 0; i < state.OrderedReferencedLabels.Count; i++) {
            var footnote = state.FindDefinition(state.OrderedReferencedLabels[i]);
            if (footnote == null) {
                continue;
            }

            sb.Append(RenderGitHubFootnoteItemHtml(footnote, context, state));
        }

        sb.Append("</ol></section>");
        return sb.ToString();
    }

    private static string RenderGitHubFootnoteItemHtml(
        FootnoteDefinitionBlock footnote,
        MarkdownBodyRenderContext context,
        HtmlFootnoteRenderState state) {
        var info = state.GetDefinitionInfo(footnote.Label);
        if (info == null) {
            return string.Empty;
        }

        var blocks = GetFootnoteBlocksForRender(footnote);
        var sb = new StringBuilder();
        sb.Append("<li id=\"fn-")
            .Append(HtmlTextEncoder.Encode(info.Value.EscapedLabel, context.Options))
            .Append("\">");

        if (blocks.Count == 0) {
            var fallback = new ParagraphBlock(new InlineSequence().Text(footnote.Text));
            sb.Append(AppendBackrefsToParagraphHtml(RenderBodyBlock(fallback, context), info.Value));
        } else {
            int finalBlockIndex = blocks.Count - 1;
            bool appendBackrefsToFinalParagraph = blocks[finalBlockIndex] is ParagraphBlock;
            for (int i = 0; i < blocks.Count; i++) {
                var rendered = RenderBodyBlock(blocks[i], context);
                if (appendBackrefsToFinalParagraph && i == finalBlockIndex) {
                    rendered = AppendBackrefsToParagraphHtml(rendered, info.Value);
                }
                sb.Append(rendered);
            }

            if (!appendBackrefsToFinalParagraph) {
                sb.Append(BuildGitHubBackrefsHtml(info.Value));
            }
        }

        sb.Append("</li>");
        return sb.ToString();
    }

    private static IReadOnlyList<IMarkdownBlock> GetFootnoteBlocksForRender(FootnoteDefinitionBlock footnote) {
        if (footnote.ChildBlocks.Count > 0) {
            return footnote.ChildBlocks;
        }

        if (footnote.ParagraphBlocks.Count > 0) {
            return footnote.ParagraphBlocks;
        }

        if (footnote.Paragraphs.Count > 0) {
            var paragraphs = new List<IMarkdownBlock>(footnote.Paragraphs.Count);
            for (int i = 0; i < footnote.Paragraphs.Count; i++) {
                paragraphs.Add(new ParagraphBlock(footnote.Paragraphs[i]));
            }
            return paragraphs;
        }

        if (!string.IsNullOrEmpty(footnote.Text)) {
            return new IMarkdownBlock[] { new ParagraphBlock(new InlineSequence().Text(footnote.Text)) };
        }

        return Array.Empty<IMarkdownBlock>();
    }

    private static string AppendBackrefsToParagraphHtml(string paragraphHtml, HtmlFootnoteDefinitionInfo info) {
        if (string.IsNullOrEmpty(paragraphHtml)) {
            return "<p>" + BuildGitHubBackrefsHtml(info) + "</p>";
        }

        const string closing = "</p>";
        if (paragraphHtml.EndsWith(closing, StringComparison.Ordinal)) {
            return paragraphHtml.Substring(0, paragraphHtml.Length - closing.Length)
                   + " "
                   + BuildGitHubBackrefsHtml(info)
                   + closing;
        }

        return paragraphHtml + "<p>" + BuildGitHubBackrefsHtml(info) + "</p>";
    }

    private static string BuildGitHubBackrefsHtml(HtmlFootnoteDefinitionInfo info) {
        var sb = new StringBuilder();
        for (int i = 0; i < info.ReferenceIds.Count; i++) {
            if (i > 0) {
                sb.Append(' ');
            }

            string backrefIndex = i == 0
                ? info.Number.ToString()
                : info.Number.ToString() + "-" + (i + 1).ToString();

            sb.Append("<a href=\"#")
                .Append(HtmlTextEncoder.Encode(info.ReferenceIds[i], HtmlRenderContext.Options))
                .Append("\" class=\"footnote-backref\" data-footnote-backref data-footnote-backref-idx=\"")
                .Append(HtmlTextEncoder.Encode(backrefIndex, HtmlRenderContext.Options))
                .Append("\" aria-label=\"Back to reference ")
                .Append(HtmlTextEncoder.Encode(backrefIndex, HtmlRenderContext.Options))
                .Append("\">")
                .Append(i == 0 ? "↩" : "↩<sup>" + (i + 1).ToString() + "</sup>")
                .Append("</a>");
        }

        return sb.ToString();
    }

    private static readonly System.Collections.Concurrent.ConcurrentDictionary<OfficeHtmlStyle, string> _unscopedBaseCssCache = new System.Collections.Concurrent.ConcurrentDictionary<OfficeHtmlStyle, string>();
    private static readonly System.Collections.Concurrent.ConcurrentDictionary<OfficeHtmlStyle, string> _defaultScopedBaseCssCache = new();

    private static string GetUnscopedBaseCss(OfficeHtmlStyle style) =>
        _unscopedBaseCssCache.GetOrAdd(style, static value =>
            value == OfficeHtmlStyle.Plain ? string.Empty : HtmlResources.GetStyleCss(value) + HtmlResources.CommonExtraCss);

    private static string GetScopedBaseCss(OfficeHtmlStyle style, string? scopeSelector) {
        if (scopeSelector == MarkdownHtmlExportOptions.DefaultCssScopeSelector) {
            return _defaultScopedBaseCssCache.GetOrAdd(style, static value =>
                ScopeCss(GetUnscopedBaseCss(value), MarkdownHtmlExportOptions.DefaultCssScopeSelector));
        }
        return ScopeCss(GetUnscopedBaseCss(style), scopeSelector);
    }

    private static string? BuildCss(MarkdownHtmlExportOptions options, out string? cssLinkTag, out string? cssToWrite, out string? extraHeadLinks) {
        cssLinkTag = null; cssToWrite = null; extraHeadLinks = null;
        // Only cache the finite built-in style set. Caller-controlled scope selectors are
        // deliberately rendered on demand so unique request values cannot grow static state.
        MarkdownVisualTheme? effectiveVisualTheme = ResolveVisualTheme(options);
        OfficeHtmlStyle effectiveStyle = NormalizeHtmlStyle(GetEffectiveStyle(options, effectiveVisualTheme));
        bool nativeThemeDefaults = effectiveVisualTheme?.SourceTheme != null;
        string baseCss = nativeThemeDefaults && options.Style == OfficeHtmlStyle.Plain
            ? HtmlResources.GetOfficeThemeCss(NormalizeScope(options.CssScopeSelector))
            : GetScopedBaseCss(effectiveStyle, options.CssScopeSelector);

        // Additional CSS/JS URLs may be included in head as link/script or inlined depending on AssetMode
        var headLinks = new LazyStringBuilder();

        OfficeHtmlStyleDelivery delivery = options.DocumentOutput.DefaultStyles;
        string? stylesheetHref = options.DocumentOutput.StylesheetHref;
        bool online = options.AssetMode == MarkdownAssetMode.Online;
        bool builtInStyles = delivery is OfficeHtmlStyleDelivery.Inline or OfficeHtmlStyleDelivery.ExternalFile;
        var cssBuilder = new LazyStringBuilder();

        // The built-in stylesheet, or the caller's own in its place: linked online, inlined offline.
        if (builtInStyles) {
            if (!string.IsNullOrEmpty(baseCss)) cssBuilder.Builder.Append(baseCss).Append('\n');
        } else if (delivery == OfficeHtmlStyleDelivery.Link) {
            if (online) cssLinkTag = $"<link rel=\"stylesheet\" href=\"{HtmlAttributeUrlEncoder.Encode(stylesheetHref, options)}\">\n";
        }
        if (nativeThemeDefaults && delivery != OfficeHtmlStyleDelivery.None) {
            cssBuilder.Builder.Append(BuildNativeThemeDefaults(options, effectiveVisualTheme!));
        }
        if (delivery == OfficeHtmlStyleDelivery.Link && !online) {
            var resolved = ResolveExternalText(stylesheetHref!, options.ExternalTextResolver);
            if (!string.IsNullOrEmpty(resolved)) cssBuilder.Builder.Append(resolved).Append('\n');
        }

        // Additional stylesheets the caller asked for, whatever happens to the built-in one.
        foreach (var href in (options.AdditionalCssHrefsIfAny ?? Enumerable.Empty<string>()).Where(u => !string.IsNullOrWhiteSpace(u))) {
            if (online) {
                headLinks.Builder.Append($"<link rel=\"stylesheet\" href=\"{HtmlAttributeUrlEncoder.Encode(href, options)}\">\n");
            } else {
                var resolved = ResolveExternalText(href, options.ExternalTextResolver);
                if (!string.IsNullOrEmpty(resolved)) cssBuilder.Builder.Append(resolved).Append('\n');
            }
        }
        extraHeadLinks = headLinks.ToString();
        if (delivery == OfficeHtmlStyleDelivery.None) return cssBuilder.ToString();

        // Explicit Markdown color overrides retain priority over the common native-theme fallback.
        var overrides = BuildThemeOverrides(options, nativeThemeDefaults ? null : effectiveVisualTheme);
        if (!string.IsNullOrEmpty(overrides)) cssBuilder.Builder.Append(overrides);
        var aggregatedCss = cssBuilder.ToString();
        if (options.DocumentOutput.StylesheetFile is { } stylesheet) {
            // The path save writes this CSS beside the page.
            cssToWrite = aggregatedCss;
            var styleId = $"omd-style:{effectiveStyle}";
            cssLinkTag = $"<link rel=\"stylesheet\" data-asset-id=\"{HtmlTextEncoder.Encode(styleId, options)}\" href=\"{HtmlAttributeUrlEncoder.Encode(stylesheet.Href, options)}\">\n";
            return string.Empty;
        }
        return aggregatedCss;
    }

    private static MarkdownVisualTheme? ResolveVisualTheme(MarkdownHtmlExportOptions options) => options.Theme?.Clone();

    private static OfficeHtmlStyle GetEffectiveStyle(MarkdownHtmlExportOptions options, MarkdownVisualTheme? visualTheme) {
        // Plain output acquires a stylesheet only through an explicit theme opt-in.
        if (visualTheme != null && (options.Style == OfficeHtmlStyle.Plain ||
            options.Theme != null && options.Style == OfficeHtmlStyle.Clean)) {
            return visualTheme.HtmlStyle;
        }

        return options.Style;
    }

    internal static OfficeHtmlStyle GetEffectiveStyle(MarkdownHtmlExportOptions options) =>
        NormalizeHtmlStyle(GetEffectiveStyle(options, ResolveVisualTheme(options)));

    private static OfficeHtmlStyle NormalizeHtmlStyle(OfficeHtmlStyle style) => style switch {
        OfficeHtmlStyle.Plain => style,
        OfficeHtmlStyle.Clean => style,
        OfficeHtmlStyle.GitHubLight => style,
        OfficeHtmlStyle.GitHubDark => style,
        OfficeHtmlStyle.GitHubLike => style,
        OfficeHtmlStyle.ChatLight => style,
        OfficeHtmlStyle.ChatDark => style,
        OfficeHtmlStyle.ChatAuto => style,
        OfficeHtmlStyle.WordLike => style,
        // The document presets map onto the Markdown stylesheet they share their look with.
        OfficeHtmlStyle.TechnicalDocument => OfficeHtmlStyle.GitHubLike,
        OfficeHtmlStyle.Report => OfficeHtmlStyle.WordLike,
        _ => OfficeHtmlStyle.Clean
    };

    private static string BuildThemeOverrides(MarkdownHtmlExportOptions options, MarkdownVisualTheme? theme) {
        if (theme == null && options.AssignedColorOverrides == null) return string.Empty;
        MarkdownHtmlColorOverrides t = BuildEffectiveThemeColors(options, theme);
        bool any = theme != null
                 || !string.IsNullOrWhiteSpace(t.AccentLight) || !string.IsNullOrWhiteSpace(t.AccentDark)
                 || !string.IsNullOrWhiteSpace(t.HeadingLight) || !string.IsNullOrWhiteSpace(t.HeadingDark)
                 || !string.IsNullOrWhiteSpace(t.TocBgLight) || !string.IsNullOrWhiteSpace(t.TocBgDark)
                 || !string.IsNullOrWhiteSpace(t.TocBorderLight) || !string.IsNullOrWhiteSpace(t.TocBorderDark)
                 || !string.IsNullOrWhiteSpace(t.ActiveLinkLight) || !string.IsNullOrWhiteSpace(t.ActiveLinkDark);
        if (!any) return string.Empty;
        var sb = new StringBuilder();
        var scope = NormalizeScope(options.CssScopeSelector);
        // Expose variables on scope for both themes
        sb.Append('\n');
        AppendThemeVariableBlock(sb, scope, t.HeadingLight, t.AccentLight, t.TocBgLight, t.TocBorderLight, t.ActiveLinkLight);
        sb.Append(CombineSelectors("html[data-theme=light]", scope)).Append(" {");
        if (!string.IsNullOrWhiteSpace(t.HeadingLight)) sb.Append(" --md-heading: ").Append(t.HeadingLight).Append(';');
        if (!string.IsNullOrWhiteSpace(t.AccentLight)) sb.Append(" --md-accent: ").Append(t.AccentLight).Append(';');
        if (!string.IsNullOrWhiteSpace(t.TocBgLight)) sb.Append(" --md-toc-bg: ").Append(t.TocBgLight).Append(';');
        if (!string.IsNullOrWhiteSpace(t.TocBorderLight)) sb.Append(" --md-toc-border: ").Append(t.TocBorderLight).Append(';');
        if (!string.IsNullOrWhiteSpace(t.ActiveLinkLight)) sb.Append(" --md-active: ").Append(t.ActiveLinkLight).Append(';');
        sb.Append(" }\n");
        sb.Append(CombineSelectors("html[data-theme=dark]", scope)).Append(" {");
        if (!string.IsNullOrWhiteSpace(t.HeadingDark)) sb.Append(" --md-heading: ").Append(t.HeadingDark).Append(';');
        if (!string.IsNullOrWhiteSpace(t.AccentDark)) sb.Append(" --md-accent: ").Append(t.AccentDark).Append(';');
        if (!string.IsNullOrWhiteSpace(t.TocBgDark)) sb.Append(" --md-toc-bg: ").Append(t.TocBgDark).Append(';');
        if (!string.IsNullOrWhiteSpace(t.TocBorderDark)) sb.Append(" --md-toc-border: ").Append(t.TocBorderDark).Append(';');
        if (!string.IsNullOrWhiteSpace(t.ActiveLinkDark)) sb.Append(" --md-active: ").Append(t.ActiveLinkDark).Append(';');
        sb.Append(" }\n");
        // Map variables to elements
        sb.Append(string.Join(", ", Descendant(scope, "h1"), Descendant(scope, "h2"), Descendant(scope, "h3"),
            Descendant(scope, "h4"), Descendant(scope, "h5"), Descendant(scope, "h6")))
          .Append(" { color: var(--md-heading, inherit); }\n");
        sb.Append(Descendant(scope, "a")).Append(" { color: var(--md-accent, #0969da); }\n");
        sb.Append(Descendant(scope, "nav.md-toc")).Append(" { background: var(--md-toc-bg, #f6f8fa); border-color: var(--md-toc-border, #d0d7de); }\n");
        sb.Append(Descendant(scope, "nav.md-toc a.active")).Append(" { color: var(--md-active, var(--md-accent, #0969da)); border-left-color: var(--md-active, var(--md-accent, #0969da)); }\n");
        // Accented borders and anchors for stronger theme feel
        sb.Append(Descendant(scope, "h2")).Append(" { border-bottom-color: var(--md-accent, #d8dee4); }\n");
        sb.Append(Descendant(scope, "blockquote")).Append(" { border-left-color: var(--md-accent, #d0d7de); }\n");
        sb.Append(Descendant(scope, "blockquote.callout")).Append(" { border-left-color: var(--md-accent, #0969da); background: var(--md-toc-bg, #f6f8fa); }\n");
        sb.Append(Descendant(scope, ".heading-anchor")).Append(" { color: var(--md-accent, inherit); }\n");
        if (theme != null) {
            var palette = theme.PaletteSnapshot;
            var table = theme.TableSnapshot;
            sb.Append(scope).Append(" { color: ").Append(palette.Text.ToCssColor()).Append("; background: ").Append(palette.Background.ToCssColor()).Append("; }\n");
            sb.Append(Descendant(scope, "table")).Append(" { border-color: ").Append(palette.Border.ToCssColor()).Append("; border-width: ").Append(OfficeIMO.Core.Internal.OfficeRoundTripText.FormatPositional(table.BorderWidth.ToPixels())).Append("px; }\n");
            if (table.EmphasizeHeader) {
                sb.Append(Descendant(scope, "th")).Append(" { background: ").Append(palette.TableHeaderBackground.ToCssColor()).Append("; color: ").Append(palette.TableHeaderText.ToCssColor()).Append("; }\n");
            } else {
                sb.Append(Descendant(scope, "th")).Append(" { background: transparent; color: inherit; }\n");
            }

            sb.Append(Descendant(scope, "th, ")).Append(Descendant(scope, "td")).Append(" { border-color: ").Append(palette.Border.ToCssColor()).Append("; border-width: ")
              .Append(OfficeIMO.Core.Internal.OfficeRoundTripText.FormatPositional(table.BorderWidth.ToPixels())).Append("px; padding: ")
              .Append(OfficeIMO.Core.Internal.OfficeRoundTripText.FormatPositional(table.CellPaddingY.ToPixels())).Append("px ")
              .Append(OfficeIMO.Core.Internal.OfficeRoundTripText.FormatPositional(table.CellPaddingX.ToPixels())).Append("px; }\n");
            if (table.BandedRows) {
                sb.Append(Descendant(scope, "tbody tr:nth-child(2n)")).Append(" { background-color: ").Append(palette.TableStripeBackground.ToCssColor()).Append("; }\n");
            } else {
                sb.Append(Descendant(scope, "tbody tr:nth-child(2n)")).Append(" { background-color: transparent; }\n");
            }
            sb.Append(Descendant(scope, "pre")).Append(" { background: ").Append(palette.CodeBackground.ToCssColor()).Append("; border-color: ").Append(palette.Border.ToCssColor()).Append("; }\n");
            sb.Append(Descendant(scope, "code")).Append(" { color: ").Append(palette.Text.ToCssColor()).Append("; }\n");
        }
        return sb.ToString();
    }

    private static string BuildNativeThemeDefaults(MarkdownHtmlExportOptions options, MarkdownVisualTheme theme) {
        OfficeTheme source = theme.EffectiveSourceTheme!;
        string scope = NormalizeScope(options.CssScopeSelector);
        string css = global::OfficeIMO.Internal.OfficeThemeCssTokens.Build(source, ":where(" + scope + ")");
        css += ":where(" + scope + ") { --office-table-cell-padding-x: " + theme.TableSnapshot.CellPaddingX.ToPoints().ToString("0.##", System.Globalization.CultureInfo.InvariantCulture) + "pt; --md-code-background: " + theme.PaletteSnapshot.CodeBackground.Resolve(source).ToCssColor() + "; }\n";
        css += ":where(" + scope + ") { --md-heading: var(--office-heading-color); --md-accent: var(--office-link); --md-toc-bg: var(--office-surface); --md-toc-border: var(--office-rule); --md-active: var(--office-link); }\n";
        if (options.DocumentOutput.Shell == OfficeHtmlShell.Document) {
            css += global::OfficeIMO.Internal.OfficeThemeCssTokens.ResolveReferences(":where(body) { background-color: var(--office-bg); }\n", source);
            // Paged consumers resolve document defaults without inheriting body variables.
            string page = "@page { margin: var(--office-page-top) var(--office-page-right) var(--office-page-bottom) var(--office-page-left); }\n";
            css += global::OfficeIMO.Internal.OfficeThemeCssTokens.ResolveReferences(page, source);
        }
        return "@layer officeimo-theme {\n" + css + "}\n";
    }

    private static MarkdownHtmlColorOverrides BuildEffectiveThemeColors(MarkdownHtmlExportOptions options, MarkdownVisualTheme? visualTheme) {
        var colors = new MarkdownHtmlColorOverrides();
        if (visualTheme != null) {
            MarkdownVisualPalette palette = visualTheme.PaletteSnapshot;
            colors.AccentLight = palette.Accent.ToCssColor();
            colors.AccentDark = palette.Accent.ToCssColor();
            colors.HeadingLight = palette.Heading.ToCssColor();
            colors.HeadingDark = palette.Heading.ToCssColor();
            colors.TocBgLight = palette.Surface.ToCssColor();
            colors.TocBgDark = palette.Surface.ToCssColor();
            colors.TocBorderLight = palette.Border.ToCssColor();
            colors.TocBorderDark = palette.Border.ToCssColor();
            colors.ActiveLinkLight = palette.Accent.ToCssColor();
            colors.ActiveLinkDark = palette.Accent.ToCssColor();
        }

        ApplyColorOverrides(colors, options.AssignedColorOverrides);
        return colors;
    }

    private static void AppendThemeVariableBlock(StringBuilder sb, string selector, string? heading, string? accent, string? tocBackground, string? tocBorder, string? activeLink) {
        sb.Append(selector).Append(" {");
        if (!string.IsNullOrWhiteSpace(heading)) sb.Append(" --md-heading: ").Append(heading).Append(';');
        if (!string.IsNullOrWhiteSpace(accent)) sb.Append(" --md-accent: ").Append(accent).Append(';');
        if (!string.IsNullOrWhiteSpace(tocBackground)) sb.Append(" --md-toc-bg: ").Append(tocBackground).Append(';');
        if (!string.IsNullOrWhiteSpace(tocBorder)) sb.Append(" --md-toc-border: ").Append(tocBorder).Append(';');
        if (!string.IsNullOrWhiteSpace(activeLink)) sb.Append(" --md-active: ").Append(activeLink).Append(';');
        sb.Append(" }\n");
    }

    private static void ApplyColorOverrides(MarkdownHtmlColorOverrides target, MarkdownHtmlColorOverrides? overrides) {
        if (overrides == null) {
            return;
        }

        target.AccentLight = NormalizeCssColor(overrides.AccentLight) ?? target.AccentLight;
        target.AccentDark = NormalizeCssColor(overrides.AccentDark) ?? target.AccentDark;
        target.HeadingLight = NormalizeCssColor(overrides.HeadingLight) ?? target.HeadingLight;
        target.HeadingDark = NormalizeCssColor(overrides.HeadingDark) ?? target.HeadingDark;
        target.TocBgLight = NormalizeCssColor(overrides.TocBgLight) ?? target.TocBgLight;
        target.TocBgDark = NormalizeCssColor(overrides.TocBgDark) ?? target.TocBgDark;
        target.TocBorderLight = NormalizeCssColor(overrides.TocBorderLight) ?? target.TocBorderLight;
        target.TocBorderDark = NormalizeCssColor(overrides.TocBorderDark) ?? target.TocBorderDark;
        target.ActiveLinkLight = NormalizeCssColor(overrides.ActiveLinkLight) ?? target.ActiveLinkLight;
        target.ActiveLinkDark = NormalizeCssColor(overrides.ActiveLinkDark) ?? target.ActiveLinkDark;
    }

    // The CSS spelling of a color override, or null when it is empty or not a color.
    private static string? NormalizeCssColor(string? value) =>
        !string.IsNullOrWhiteSpace(value) && OfficeColor.TryParse(value, out OfficeColor color) ? color.ToCssColor() : null;

    internal static string ResolveExternalText(string? url, MarkdownExternalTextResolver? resolver) {
        if (string.IsNullOrWhiteSpace(url)
            || !Uri.TryCreate(url, UriKind.Absolute, out Uri? uri)
            || (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps)
            || resolver == null) {
            return string.Empty;
        }

        return resolver(uri) ?? string.Empty;
    }

    internal static string ScopeCss(string? css, string? scopeSelector) {
        string cssText = css ?? string.Empty;
        if (cssText.Length == 0) return string.Empty;
        string scope = NormalizeScope(scopeSelector);
        // Naive scoping: prefix common selectors with the scope to avoid global bleed.
        // This is intentionally conservative.
        var s = cssText.Replace("code[class*=\"language-\"]", scope + " code[class*=\\\"language-\\\"]")
                   .Replace("pre[class*=\"language-\"]", scope + " pre[class*=\\\"language-\\\"]")
                   .Replace("pre[class*=\"language-\"] code", scope + " pre[class*=\\\"language-\\\"] code");
        // Also prefix top-level element rules we own
        s = s.Replace("article.markdown-body", scope);
        return s;
    }

    private static string NormalizeScope(string? scopeSelector) {
        string selector = scopeSelector ?? string.Empty;
        if (string.IsNullOrWhiteSpace(selector)) return "body";
        return selector.Trim();
    }

    private static string CombineSelectors(string prefix, string scope) {
        if (string.IsNullOrEmpty(prefix)) return scope;
        if (string.IsNullOrEmpty(scope)) return prefix;
        return prefix + " " + scope;
    }

    private static string Descendant(string scope, string selector) {
        if (string.IsNullOrEmpty(scope)) return selector;
        if (string.IsNullOrEmpty(selector)) return scope;
        return scope + " " + selector;
    }
}
