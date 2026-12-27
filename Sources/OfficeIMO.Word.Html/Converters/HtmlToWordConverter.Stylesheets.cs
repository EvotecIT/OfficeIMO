using AngleSharp;
using AngleSharp.Css;
using AngleSharp.Css.Dom;
using AngleSharp.Css.Parser;
using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using AngleSharp.Io;
using OfficeIMO.Html;
using System.Collections.Concurrent;
using System.Net;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using OfficeIMO.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        internal bool HasAppliedExternalStylesheet { get; private set; }

        private async Task LoadAndParseCssAsync(Url url, CancellationToken cancellationToken, string? media = null) {
            if (!Uri.TryCreate(url.Href, UriKind.Absolute, out var uri)) {
                return;
            }

            if (!TryApplyStylesheetUriPolicy(uri, url.Href)) {
                return;
            }

            try {
                DecodedStylesheet? stylesheet = await FetchCssStringAsync(uri, url.Href, cancellationToken).ConfigureAwait(false);
                if (stylesheet.HasValue) {
                    ParseCss(stylesheet.Value, url.Href, media);
                }
            } catch (OperationCanceledException ex) when (!cancellationToken.IsCancellationRequested) {
                AddDiagnostic(_options, "stylesheet-load-timed-out", "Stylesheet resource timed out or was canceled by the resource pipeline and was skipped.", url.Href, ex);
            } catch (OperationCanceledException) {
                throw;
            } catch (HtmlResourcePolicyException ex) {
                AddDiagnostic(_options, "stylesheet-resource-rejected-by-policy", "Stylesheet resource was skipped because its address or redirect destination is not allowed by the current stylesheet policy.", url.Href, ex);
            } catch (HttpRequestException ex) {
                AddDiagnostic(_options, "stylesheet-transport-failed", "Stylesheet resource could not be fetched and was skipped.", url.Href, ex);
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.HtmlWord) {
                throw;
            } catch (Exception ex) {
                AddDiagnostic(_options, "stylesheet-load-failed", "Stylesheet resource could not be loaded and was skipped.", url.Href, ex);
            }
        }

        private void TryLoadCssFromFileUrl(Url url, string? media = null) {
            if (!Uri.TryCreate(url.Href, UriKind.Absolute, out var fileUri) || !fileUri.IsFile) {
                return;
            }

            if (!TryApplyStylesheetUriPolicy(fileUri, url.Href)) {
                return;
            }

            var localPath = fileUri.LocalPath;
            if (string.IsNullOrEmpty(localPath) || !File.Exists(localPath)) {
                return;
            }

            ParseCss(ReadCssFileWithLimit(localPath), localPath, media);
        }

        private async Task<DecodedStylesheet?> FetchCssStringAsync(Uri uri, string source, CancellationToken cancellationToken) {
            using var cts = _resourceTimeout.HasValue
                ? CancellationTokenSource.CreateLinkedTokenSource(cancellationToken)
                : null;
            var token = cts?.Token ?? cancellationToken;
            if (cts != null && _resourceTimeout.HasValue) {
                cts.CancelAfter(_resourceTimeout.Value);
            }

            using var response = await FetchRemoteResourceAsync(
                uri, _options.AllowedStylesheetUriSchemes, _options.AllowedStylesheetHosts, token).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode) {
                AddDiagnostic(_options, "stylesheet-http-status-rejected", "Stylesheet resource returned a non-success status and was skipped.", source, new HttpRequestException($"{(int)response.StatusCode} {response.StatusCode}"));
                return null;
            }

            var contentType = response.Content.Headers.ContentType?.MediaType;
            if (!IsStylesheetContentTypeAllowed(contentType)) {
                AddDiagnostic(_options, "stylesheet-content-type-rejected", "Stylesheet resource content type is not allowed and was skipped.", source, new HtmlResourceContentTypeException($"Stylesheet content type '{contentType}' is not allowed."));
                return null;
            }

            return await ReadCssContentWithLimitAsync(response.Content, source, token).ConfigureAwait(false);
        }

        private async Task<DecodedStylesheet> ReadCssContentWithLimitAsync(HttpContent content, string source, CancellationToken cancellationToken) {
            var readLimit = GetCssReadLimit();
            if (readLimit.Limit.HasValue && content.Headers.ContentLength.HasValue && content.Headers.ContentLength.Value > readLimit.Limit.Value) {
                if (readLimit.LimitedByTotalBudget) {
                    ThrowLimitExceeded(_options, "css-total-size-limit-exceeded", "Total CSS size exceeded the configured conversion limit.", source, _cssBytesUsed + content.Headers.ContentLength.Value, _options.Limits.MaxTotalCssBytes!.Value);
                }

                ThrowLimitExceeded(_options, "css-size-limit-exceeded", "CSS size exceeded the configured conversion limit.", source, content.Headers.ContentLength.Value, readLimit.Limit.Value);
            }

            using var stream = await content.ReadAsStreamAsync().ConfigureAwait(false);
            using var memory = new MemoryStream();
            var buffer = new byte[81920];
            long total = 0;
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
#if NET8_0_OR_GREATER
                var read = await stream.ReadAsync(buffer.AsMemory(0, buffer.Length), cancellationToken).ConfigureAwait(false);
#else
                var read = await stream.ReadAsync(buffer, 0, buffer.Length).ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();
#endif
                if (read == 0) {
                    break;
                }

                total += read;
                if (readLimit.Limit.HasValue && total > readLimit.Limit.Value) {
                    if (readLimit.LimitedByTotalBudget) {
                        ThrowLimitExceeded(_options, "css-total-size-limit-exceeded", "Total CSS size exceeded the configured conversion limit.", source, _cssBytesUsed + total, _options.Limits.MaxTotalCssBytes!.Value);
                    }

                    ThrowLimitExceeded(_options, "css-size-limit-exceeded", "CSS size exceeded the configured conversion limit.", source, total, readLimit.Limit.Value);
                }

                memory.Write(buffer, 0, read);
            }

            byte[] bytes = memory.ToArray();
            return new DecodedStylesheet(
                HtmlTextEncodingResolver.Default.DecodeCss(bytes, content.Headers.ContentType?.ToString()),
                bytes.LongLength);
        }

        private DecodedStylesheet ReadCssFileWithLimit(string path) {
            var readLimit = GetCssReadLimit();
            if (readLimit.Limit.HasValue) {
                var length = new FileInfo(path).Length;
                if (length > readLimit.Limit.Value) {
                    if (readLimit.LimitedByTotalBudget) {
                        ThrowLimitExceeded(_options, "css-total-size-limit-exceeded", "Total CSS size exceeded the configured conversion limit.", path, _cssBytesUsed + length, _options.Limits.MaxTotalCssBytes!.Value);
                    }

                    ThrowLimitExceeded(_options, "css-size-limit-exceeded", "CSS size exceeded the configured conversion limit.", path, length, readLimit.Limit.Value);
                }
            }

            byte[] bytes = File.ReadAllBytes(path);
            try {
                return new DecodedStylesheet(HtmlTextEncodingResolver.Default.DecodeCss(bytes), bytes.LongLength);
            } catch (DecoderFallbackException exception) {
                AddDiagnostic(
                    _options,
                    "stylesheet-encoding-failed",
                    "Stylesheet resource used an unsupported encoding or invalid byte sequence and was skipped.",
                    path,
                    exception);
                return new DecodedStylesheet(string.Empty, bytes.LongLength);
            }
        }

        private bool TryApplyStylesheetUriPolicy(Uri uri, string source) {
            if (!IsStylesheetSchemeAllowed(uri.Scheme, out var detail)) {
                AddDiagnostic(_options, "stylesheet-resource-rejected-by-policy", "Stylesheet resource was skipped because its URI is not allowed by the current stylesheet policy.", source, new HtmlResourcePolicyException(detail));
                return false;
            }

            if (!uri.IsFile && _options.AllowedStylesheetHosts.Count > 0 && !_options.AllowedStylesheetHosts.Contains(uri.Host)) {
                detail = $"Stylesheet host '{uri.Host}' is not allowed.";
                AddDiagnostic(_options, "stylesheet-resource-rejected-by-policy", "Stylesheet resource was skipped because its URI is not allowed by the current stylesheet policy.", source, new HtmlResourcePolicyException(detail));
                return false;
            }

            return true;
        }

        private bool TryApplyLocalStylesheetPolicy(string source) {
            if (IsStylesheetSchemeAllowed(Uri.UriSchemeFile, out var detail)) {
                return true;
            }

            AddDiagnostic(_options, "stylesheet-resource-rejected-by-policy", "Stylesheet resource was skipped because its URI is not allowed by the current stylesheet policy.", source, new HtmlResourcePolicyException(detail));
            return false;
        }

        private bool IsStylesheetSchemeAllowed(string scheme, out string detail) {
            if (_options.AllowedStylesheetUriSchemes.Contains(scheme)) {
                detail = string.Empty;
                return true;
            }

            detail = $"Stylesheet URI scheme '{scheme}' is not allowed.";
            return false;
        }

        private bool IsStylesheetContentTypeAllowed(string? contentType) {
            if (!_options.ValidateStylesheetContentTypes || string.IsNullOrWhiteSpace(contentType)) {
                return true;
            }

            return _options.AllowedStylesheetContentTypes.Contains(contentType!.Trim());
        }

        /// <summary>Applies the paragraph style mapped to the element's first mapped CSS class.</summary>
        /// <returns><see langword="true"/> when a class selected a paragraph style.</returns>
        private bool ApplyClassStyle(IElement element, WordParagraph paragraph, HtmlWordExportOptions options) {
            string? classAttr = element.GetAttribute("class");
            if (string.IsNullOrWhiteSpace(classAttr)) {
                return false;
            }

            // HTML separates class names with any ASCII whitespace.
            foreach (var cls in (classAttr ?? string.Empty).Split(new[] { ' ', '\t', '\n', '\r', '\f' }, StringSplitOptions.RemoveEmptyEntries)) {
                if (options.ClassStyles.TryGetValue(cls, out var style)) {
                    paragraph.Style = style;
                    return true;
                }

                if (options.PreferDocumentStyles && paragraph._document is { } document &&
                    FindDocumentParagraphStyle(document, cls) is { } documentStyleId) {
                    paragraph.StyleId(documentStyleId);
                    return true;
                }

                // Stylesheet mappings are inferred from CSS formatting: a document style outranks them, and
                // IgnoreCssFormatting leaves them out.
                if (!options.IgnoreCssFormatting && _cssClassStyles.TryGetValue(cls, out style)) {
                    paragraph.Style = style;
                    return true;
                }

                var args = WordHtmlConverterExtensions.OnStyleMissing(options, paragraph, cls);
                if (args.Style.HasValue) {
                    paragraph.Style = args.Style.Value;
                    return true;
                }
                if (!string.IsNullOrEmpty(args.StyleId)) {
                    paragraph.StyleId(args.StyleId!);
                    return true;
                }
            }
            return false;
        }

        private void ParseCss(string css, string? key = null, string? media = null) =>
            ParseCss(css, Encoding.UTF8.GetByteCount(css), key, media);

        private void ParseCss(DecodedStylesheet stylesheet, string? key = null, string? media = null) =>
            ParseCss(stylesheet.Text, stylesheet.EncodedByteCount, key, media);

        private void ParseCss(string css, long encodedByteCount, string? key, string? media) {
            ValidateCssLimit(encodedByteCount, key);
            if (string.IsNullOrWhiteSpace(css)) {
                return;
            }

            _pageStylesheets.Add((css, media));
            var cacheKey = ComputeHash(css);
            if (!_stylesheetCache.TryGetValue(cacheKey, out var rules)) {
                try {
                    var sheet = HtmlCssProviderParsers.ParseStyleSheet(css);
                    _useCanonicalLayerCascade |= ContainsLayerRule(sheet.Rules);
                    rules = sheet.Rules.OfType<ICssStyleRule>().ToArray();
                    _stylesheetCache[cacheKey] = rules;
                } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Html) {
                    ThrowLimitExceeded(_options, exception.Code!, exception.Message,
                        exception.LimitName, exception.Actual, exception.Limit);
                    return;
                } catch (Exception) {
                    _stylesheetCache[cacheKey] = Array.Empty<ICssStyleRule>();
                    return;
                }
            }

            if (!string.IsNullOrWhiteSpace(key) && (rules.Length > 0 || _useCanonicalLayerCascade)) {
                HasAppliedExternalStylesheet = true;
            }

            foreach (var rule in rules) {
                RecordCssRule(rule);
                _cssRules.Add(rule);

                var mapped = CssStyleMapper.MapParagraphStyle(rule.Style?.CssText);
                if (mapped.HasValue) {
                    var selectorText = rule.SelectorText;
                    if (!string.IsNullOrWhiteSpace(selectorText)) {
                        foreach (var part in selectorText.Split(',')) {
                            foreach (Match match in _classRegex.Matches(part)) {
                                _cssClassStyles[match.Groups[1].Value] = mapped.Value;
                            }
                        }
                    }
                }
            }
        }

        private static bool ContainsLayerRule(IEnumerable<ICssRule> rules) {
            var pending = new Stack<ICssRule>(rules);
            while (pending.Count > 0) {
                ICssRule rule = pending.Pop();
                if (rule is ICssLayerRule) return true;
                if (rule is ICssGroupingRule group) {
                    foreach (ICssRule child in group.Rules) pending.Push(child);
                }
            }
            return false;
        }

        private readonly struct DecodedStylesheet {
            internal DecodedStylesheet(string text, long encodedByteCount) {
                Text = text;
                EncodedByteCount = encodedByteCount;
            }

            internal string Text { get; }
            internal long EncodedByteCount { get; }
        }

        private static string ComputeHash(string content) {
            using var sha = SHA256.Create();
            var bytes = sha.ComputeHash(Encoding.UTF8.GetBytes(content));
            return OfficeRuntimeCompatibility.ToHexString(bytes);
        }

        private static readonly HashSet<string> _inheritedCssProperties = new(StringComparer.OrdinalIgnoreCase) {
            "color",
            "direction",
            "font",
            "font-family",
            "font-size",
            "font-style",
            "font-variant",
            "font-weight",
            "letter-spacing",
            "line-height",
            "text-align",
            "text-decoration",
            "text-transform",
            "white-space",
        };

        private void ApplyCssToElement(IElement element) {
            if (_options.IgnoreCssFormatting) {
                RemoveCssFormatting(element);
            }
            if (_cssRules.Count == 0) {
                ResolveComputedFontSizePixels(element);
                ReportUnsupportedInlineCssDiagnostics(element);
                return;
            }

            var accumulated = new Dictionary<string, (string Value, Priority Specificity, bool Important, int Order)>(
                StringComparer.OrdinalIgnoreCase);
            var cascadeOrigins = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            var ancestors = new List<IElement>();
            var parent = element.ParentElement;
            while (parent != null) {
                ancestors.Add(parent);
                parent = parent.ParentElement;
            }
            ancestors.Reverse();

            int cascadeOrigin = 0;
            foreach (var ancestor in ancestors) {
                var inherited = CollectCssDeclarations(ancestor, inheritedOnly: true);
                foreach (var kvp in inherited) {
                    accumulated[kvp.Key] = kvp.Value;
                    cascadeOrigins[kvp.Key] = cascadeOrigin;
                }
                cascadeOrigin++;
            }

            var own = CollectCssDeclarations(element, inheritedOnly: false);
            if (_options.IgnoreCssFormatting) {
                RemoveCssFormatting(own);
            }
            if (!_computedFontSizePixels.ContainsKey(element)) {
                CacheComputedFontSizePixels(element, own);
            }
            foreach (var kvp in own) {
                accumulated[kvp.Key] = kvp.Value;
                cascadeOrigins[kvp.Key] = cascadeOrigin;
            }
            string? directionAttribute = element.GetAttribute("dir");
            if (!own.ContainsKey("direction")) {
                if (directionAttribute?.Equals("ltr", StringComparison.OrdinalIgnoreCase) == true) {
                    _directionAttributeOverrides[element] = false;
                } else if (directionAttribute?.Equals("rtl", StringComparison.OrdinalIgnoreCase) == true) {
                    _directionAttributeOverrides[element] = true;
                }
            }

            if (_options.IgnoreCssFormatting) {
                RemoveCssFormatting(accumulated);
            }
            if (accumulated.Count > 0) {
                IReadOnlyDictionary<string, string> diagnosticDeclarations = own
                    .ToDictionary(pair => pair.Key, pair => pair.Value.Value, StringComparer.OrdinalIgnoreCase);
                ReportUnsupportedCssDiagnostics(
                    element,
                    diagnosticDeclarations);
                var sb = new StringBuilder();
                foreach (var kvp in OrderCssDeclarationsForReplay(accumulated, cascadeOrigins)) {
                    sb.Append(kvp.Key).Append(':').Append(kvp.Value.Value).Append(';');
                }
                element.SetAttribute("style", sb.ToString());
            }
        }

        private double ResolveRootFontSizePixels(IElement? root) {
            if (root == null) {
                return _renderDevice.FontSize;
            }

            var declarations = CollectCssDeclarations(root, inheritedOnly: false);
            if (!TryResolveRootFontSizePixels(declarations, out double pixels)) {
                return _renderDevice.FontSize;
            }

            return pixels;
        }

        private Dictionary<string, (string Value, Priority Specificity, bool Important, int Order)> CollectCssDeclarations(IElement element, bool inheritedOnly,
            IReadOnlyList<ICssStyleRule>? matchedRules = null) {
            var accumulated = new Dictionary<string, (string Value, Priority Specificity, bool Important, int Order)>(
                StringComparer.OrdinalIgnoreCase);
            int declarationOrder = 0;

            // ARIA table styles were resolved against the source DOM before native
            // nodes were inserted. Match only their materialized inline declarations
            // here; selectors for synthetic table/tr/td nodes never matched the page.
            IReadOnlyList<ICssStyleRule> rules = matchedRules ?? _cssRules;
            int ruleCount = _materializedRoleTableElements.Contains(element) ? 0 : rules.Count;
            for (int ruleIndex = 0; ruleIndex < ruleCount; ruleIndex++) {
                var rule = rules[ruleIndex];
                var selector = rule.Selector;
                if (selector != null && matchedRules == null) {
                    RecordSelectorEvaluation(_cssProcessingBudget);
                }
                if (selector != null && (matchedRules != null || SelectorMatches(rule, element))) {
                    var specificity = selector.Specificity;
                    foreach (var property in rule.Style) {
                        if (inheritedOnly && !_inheritedCssProperties.Contains(property.Name)) {
                            continue;
                        }
                        ApplyCssCandidate(accumulated, property.Name, property.Value, specificity, property.IsImportant, declarationOrder++);
                    }
                }
            }

            var inline = element.GetAttribute("style");
            if (!string.IsNullOrEmpty(inline)) {
                try {
                    var declaration = ParseInlineDeclaration(inline);
                    foreach (var property in declaration) {
                        if (inheritedOnly && !_inheritedCssProperties.Contains(property.Name)) {
                            continue;
                        }
                        ApplyCssCandidate(accumulated, property.Name, property.Value, Priority.Inline, property.IsImportant, declarationOrder++);
                    }
                } catch (Exception) {
                    // ignore invalid inline style
                }
            }

            return accumulated;
        }

        private static IReadOnlyList<KeyValuePair<string, (string Value, Priority Specificity, bool Important, int Order)>>
            OrderCssDeclarationsForReplay(
                Dictionary<string, (string Value, Priority Specificity, bool Important, int Order)> declarations,
                IReadOnlyDictionary<string, int> cascadeOrigins) {
            var ordered = declarations
                .Select((declaration, index) => (
                    Declaration: declaration,
                    Origin: cascadeOrigins[declaration.Key],
                    Index: index))
                .ToList();

            ordered.Sort((left, right) => {
                int comparison = left.Origin.CompareTo(right.Origin);
                if (comparison != 0) {
                    return comparison;
                }

                comparison = left.Declaration.Value.Important.CompareTo(right.Declaration.Value.Important);
                if (comparison != 0) {
                    return comparison;
                }

                if (left.Declaration.Value.Specificity != right.Declaration.Value.Specificity) {
                    return left.Declaration.Value.Specificity > right.Declaration.Value.Specificity ? 1 : -1;
                }

                comparison = left.Declaration.Value.Order.CompareTo(right.Declaration.Value.Order);
                return comparison != 0 ? comparison : left.Index.CompareTo(right.Index);
            });

            return ordered.Select(item => item.Declaration).ToList();
        }

        private void RecordCssRule(ICssStyleRule rule) {
            int declarationCount = rule.Style?.Length ?? 0;
            if (declarationCount == 0) return;
            foreach (string selector in HtmlComputedStyleEngine.SplitSelectorList(rule.SelectorText ?? string.Empty)) {
                if (string.IsNullOrWhiteSpace(selector)) continue;
                try {
                    _cssProcessingBudget.RecordRule(declarationCount);
                } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Html) {
                    ThrowLimitExceeded(_options, exception.Code!, exception.Message,
                        exception.LimitName, exception.Actual, exception.Limit);
                }
            }
        }

        private void RecordSelectorEvaluation(HtmlCssProcessingBudget budget) {
            try {
                budget.RecordSelectorEvaluation();
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Html) {
                ThrowLimitExceeded(_options, exception.Code!, exception.Message,
                    exception.LimitName, exception.Actual, exception.Limit);
            }
        }

        private static bool SelectorMatches(ICssStyleRule rule, IElement element) {
            if (rule.Selector?.Match(element, null) == true) {
                return true;
            }

            var selectorText = rule.SelectorText;
            if (string.IsNullOrWhiteSpace(selectorText)) {
                return false;
            }

            foreach (var selector in selectorText.Split(',')) {
                if (SimpleSelectorMatches(selector.Trim(), element)) {
                    return true;
                }
            }

            return false;
        }

        private static bool SimpleSelectorMatches(string selector, IElement element) {
            if (string.IsNullOrWhiteSpace(selector) ||
                selector.IndexOfAny(new[] { ' ', '>', '+', '~', '[', ']' }) >= 0) {
                return false;
            }

            var pseudoIndex = selector.IndexOf(':');
            if (pseudoIndex >= 0) {
                selector = selector.Substring(0, pseudoIndex);
            }

            if (string.IsNullOrWhiteSpace(selector)) {
                return false;
            }

            string? expectedId = null;
            var hashIndex = selector.IndexOf('#');
            if (hashIndex >= 0) {
                var idEnd = selector.IndexOf('.', hashIndex + 1);
                expectedId = idEnd >= 0 ? selector.Substring(hashIndex + 1, idEnd - hashIndex - 1) : selector.Substring(hashIndex + 1);
                selector = selector.Remove(hashIndex, expectedId.Length + 1);
            }

            if (!string.IsNullOrEmpty(expectedId) && !string.Equals(element.Id, expectedId, StringComparison.Ordinal)) {
                return false;
            }

            var classMatches = _classRegex.Matches(selector);
            var classAttribute = element.GetAttribute("class") ?? string.Empty;
            var classes = new HashSet<string>(
                classAttribute.Split(new[] { ' ', '\t', '\r', '\n', '\f' }, StringSplitOptions.RemoveEmptyEntries),
                StringComparer.Ordinal);
            foreach (Match match in classMatches) {
                if (!classes.Contains(match.Groups[1].Value)) {
                    return false;
                }
            }

            var tagEnd = selector.IndexOf('.');
            var tag = tagEnd >= 0 ? selector.Substring(0, tagEnd) : selector;
            if (!string.IsNullOrWhiteSpace(tag) && !string.Equals(element.TagName, tag, StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            return !string.IsNullOrWhiteSpace(tag) || classMatches.Count > 0 || !string.IsNullOrEmpty(expectedId);
        }

        private static void ApplyCssCandidate(
            Dictionary<string, (string Value, Priority Specificity, bool Important, int Order)> accumulated,
            string name,
            string value,
            Priority specificity,
            bool important,
            int order) {
            var candidate = (Value: value, Specificity: specificity, Important: important, Order: order);
            if (!accumulated.TryGetValue(name, out var existing)) {
                accumulated[name] = candidate;
            } else if (candidate.Important != existing.Important) {
                if (candidate.Important) {
                    accumulated[name] = candidate;
                }
            } else if (specificity > existing.Specificity || (specificity == existing.Specificity && order >= existing.Order)) {
                accumulated[name] = candidate;
            }
        }
    }
}
