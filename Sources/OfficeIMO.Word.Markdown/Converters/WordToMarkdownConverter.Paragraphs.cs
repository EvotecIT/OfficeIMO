using OfficeIMO.Core.Internal;
using OfficeIMO.Markdown;

namespace OfficeIMO.Word.Markdown {
    internal partial class WordToMarkdownConverter {
        internal string ConvertParagraph(WordParagraph paragraph, WordMarkdownExportOptions options, bool? hasCheckboxOverride = null, bool checkboxCheckedOverride = false) {
            const string codeLangPrefix = "CodeLang_";
            string? styleId = paragraph.StyleId;
            if (styleId is { Length: > 0 } sid && sid.StartsWith(codeLangPrefix, StringComparison.Ordinal)) {
                var runs = paragraph.GetRuns(WordContentControlExpansion.TextControls)
                    .Where(r => !string.IsNullOrEmpty(r.Text))
                    .ToList();
                if (runs.Count > 0) {
                    string language = sid.Substring(codeLangPrefix.Length);
                    string code = string.Concat(runs.Select(r => r.Text));
                    return $"```{language}\n{code}\n```";
                }
            }

            var sb = new StringBuilder();

            int quoteDepth = GetBlockquoteDepth(paragraph);
            if (quoteDepth > 0) {
                sb.Append(string.Join(" ", Enumerable.Repeat(">", quoteDepth))).Append(' ');
            }

            int? headingLevel = paragraph.Style.HasValue
                ? WordHeadingStyleMapper.GetLevelForHeadingStyle(paragraph.Style.Value)
                : (int?)null;
            bool isHeading = headingLevel.HasValue && headingLevel.Value > 0;
            if (isHeading) {
                sb.Append(new string('#', headingLevel!.Value)).Append(' ');
                sb.Append(MarkdownEscaper.EscapeText(GetWrittenLabel(paragraph)));
            }

            var listInfo = isHeading ? null : WordDocumentTraversal.GetListInfo(paragraph);
            if (listInfo != null && IsListItem(listInfo.Value)) {
                int level = ValidateListLevel(listInfo.Value.Level, options.MaxListNestingDepth);
                sb.Append(new string(' ', checked(level * 2)));
                sb.Append(listInfo.Value.Ordered ? "1. " : "- ");
                // Task list (checkbox) mapping — look across all runs in the underlying paragraph
                bool hasCheckbox = hasCheckboxOverride ?? paragraph.IsCheckBox;
                bool done = hasCheckboxOverride.HasValue ? checkboxCheckedOverride : (paragraph.CheckBox?.IsChecked == true);
                if (!hasCheckbox && !hasCheckboxOverride.HasValue) {
                    try {
                        foreach (var r in paragraph.GetRuns(WordContentControlExpansion.TextControls)) { if (r.IsCheckBox) { hasCheckbox = true; done = r.CheckBox?.IsChecked == true; break; } }
                    } catch { /* best-effort */ }
                }
                if (hasCheckbox) sb.Append(done ? "[x] " : "[ ] ");
            } else if (listInfo != null) {
                sb.Append(MarkdownEscaper.EscapeTextAndLineStarts(GetWrittenLabel(paragraph)));
            }

            sb.Append(RenderRuns(paragraph, options));

            return sb.ToString();
        }

        private static readonly System.Collections.Generic.HashSet<string> KnownMonospaceFonts = new System.Collections.Generic.HashSet<string>(System.StringComparer.OrdinalIgnoreCase) {
            "Consolas", "Courier", "Courier New", "Lucida Console", "DejaVu Sans Mono",
            "Menlo", "Monaco", "Inconsolata", "Source Code Pro", "Fira Code",
            "Cascadia Mono", "Cascadia Code", "JetBrains Mono"
        };

        private static string? ResolveConfiguredCodeFont(string? configuredFontFamily) {
            if (string.IsNullOrWhiteSpace(configuredFontFamily)) {
                return null;
            }

            return WordFontResolver.ToDocumentFont(configuredFontFamily);
        }

        private static string? ResolveImplicitCodeFont() {
            var font = WordFontResolver.Resolve("monospace");
            if (string.IsNullOrWhiteSpace(font)) {
                return null;
            }

            var fontValue = font!;

            if (KnownMonospaceFonts.Contains(fontValue) || fontValue.IndexOf("Mono", StringComparison.OrdinalIgnoreCase) >= 0) {
                return fontValue;
            }

            return null;
        }

        internal string RenderRuns(WordParagraph paragraph, WordMarkdownExportOptions options) {
            var sb = new StringBuilder();
            // Inline code detection:
            // 1) If caller specifies options.CodeFontFamily, treat runs with that font as code
            // 2) Else, treat runs with the platform monospace (WordFontResolver.Resolve("monospace")) as code
            // 3) Else, fallback to a conservative known-monospace allowlist or names containing "Mono"
            string? preferredCodeFont = ResolveConfiguredCodeFont(options.CodeFontFamily);
            string? implicitCodeFont = ResolveImplicitCodeFont();
            foreach (var run in paragraph.GetRuns(WordContentControlExpansion.TextControls)) {
                // Respect explicit line breaks embedded in runs (non-page breaks)
                bool textBreaks = HasTextLineBreaks(run);
                if (run.Break != null && run.PageBreak == null && !textBreaks) {
                    // Emit as <br/> marker to stay safe inside tables; the Markdown reader will
                    // translate this back into a hard break when converting to Word/HTML.
                    if (sb.Length > 0) sb.Append("<br/>");
                }
                if (run.IsCheckBox) {
                    continue;
                }

                foreach ((string? text, WordImage? image, WordNoteMark? note) in run.GetOrderedContent()) {
                    if (image != null) sb.Append(RenderImage(image, options));
                    if (note is { } reference) sb.Append("[^").Append(NoteLabel(reference.Id, reference.IsEndnote)).Append(']');
                    if (text == null) continue;
                    string[] lines = textBreaks ? text.Split('\n') : new[] { text };
                    for (int line = 0; line < lines.Length; line++) {
                        if (line > 0) sb.Append("<br/>");
                        if (lines[line].Length > 0) sb.Append(FormatRunText(run, lines[line], options, preferredCodeFont, implicitCodeFont));
                    }
                }
            }

            return sb.ToString();
        }

        private static string FormatRunText(WordParagraph run, string text, WordMarkdownExportOptions options, string? preferredCodeFont, string? implicitCodeFont) {
            if (run.Bold && run.Italic) {
                text = $"***{text}***";
            } else if (run.Bold) {
                text = $"**{text}**";
            } else if (run.Italic) {
                text = $"*{text}*";
            }

            if (options.IncludeUnderline && run.Underline) {
                text = $"<u>{text}</u>";
            }

            if (run.Strikethrough) {
                text = $"~~{text}~~";
            }

            if (options.IncludeHighlight && run.Highlight.HasValue && run.Highlight.Value != WordHighlightColor.None) {
                text = $"=={text}==";
            }

            bool code = false;
            var runFont = run.FontFamily;
            if (!string.IsNullOrEmpty(runFont)) {
                if (!string.IsNullOrEmpty(preferredCodeFont)) {
                    code = string.Equals(runFont, preferredCodeFont, StringComparison.OrdinalIgnoreCase);
                }
                if (!code && !string.IsNullOrEmpty(implicitCodeFont)) {
                    code = string.Equals(runFont, implicitCodeFont, StringComparison.OrdinalIgnoreCase);
                }
                if (!code) {
                    code = KnownMonospaceFonts.Contains(runFont!) || runFont!.IndexOf("Mono", StringComparison.OrdinalIgnoreCase) >= 0;
                }
            }
            if (code) {
                // Choose a fence that is one longer than the longest run of backticks in the text
                int longest = 0; int current = 0;
                foreach (char ch in text) { if (ch == '`') { current++; longest = current > longest ? current : longest; } else { current = 0; } }
                int fenceLen = longest + 1; if (fenceLen < 1) fenceLen = 1;
                string fence = new string('`', fenceLen);
                text = fence + text + fence;
            }

            string? hyperlinkTarget = run.IsHyperlink ? GetHyperlinkTarget(run.Hyperlink) : null;
            if (hyperlinkTarget != null) {
                text = $"[{text}]({hyperlinkTarget})";
            }

            return text;
        }

        internal string RenderNote(IReadOnlyList<WordParagraph>? paragraphs, WordMarkdownExportOptions options) {
            if (paragraphs == null || paragraphs.Count == 0) return string.Empty;
            var sb = new StringBuilder();
            for (int i = 0; i < paragraphs.Count; i++) {
                if (i > 0) sb.Append(' ');
                sb.Append(RenderRuns(paragraphs[i], options));
            }
            return sb.ToString();
        }

        internal string RenderImage(WordImage image, WordMarkdownExportOptions options) {
            if (image == null) {
                return string.Empty;
            }

            string alt = image.AltText ?? string.Empty;
            if (image.IsExternal && options.FallbackExternalImagesToLinks) {
                string source = image.ExternalUri?.ToString() ?? image.FilePath;
                if (string.IsNullOrWhiteSpace(source)) {
                    source = image.ExternalRelationshipId ?? string.Empty;
                }

                options.Warn($"Externally linked image '{source}' was emitted as a Markdown image reference because the binary payload is not stored in the Word package.");
                return $"![{alt}]({source})";
            }

            if (!image.IsExternal && !image.HasContent) {
                options.Warn(MissingImageWarning);
                return $"![{alt}]()";
            }

            if (options.ImageExportMode == OfficeImageExportMode.Files) {
                string directory = options.ImageDirectory ?? Directory.GetCurrentDirectory();
                string extension = Path.GetExtension(image.FilePath);
                if (string.IsNullOrEmpty(extension)) {
                    extension = ".png";
                }
                string fileName = BuildSafeImageFileName(image.FileName, extension, options.ImageFileNamePrefix);

                string targetPath = Path.Combine(directory, fileName);
                WriteImageFile(image, targetPath);

                return $"![{alt}]({BuildImageLink(fileName, options)})";
            } else {
                byte[] bytes = ReadEmbeddedImageBytes(image, options);
                string extension = Path.GetExtension(image.FilePath);
                string mime = extension switch {
                    ".jpg" => "image/jpeg",
                    ".jpeg" => "image/jpeg",
                    ".gif" => "image/gif",
                    ".bmp" => "image/bmp",
                    _ => "image/png"
                };
                string base64 = System.Convert.ToBase64String(bytes);
                return $"![{alt}](data:{mime};base64,{base64})";
            }
        }

        private const int MaximumBlockquoteDepth = 64;

        /// <summary>
        /// The Markdown quote depth of a paragraph: the levels its direct indent adds to its paragraph style's own
        /// indent, plus one when that style is the document's quote style, found by its built-in name.
        /// </summary>
        private static int GetBlockquoteDepth(WordParagraph paragraph) {
            int direct = paragraph.IndentStart.HasValue ? checked((int)paragraph.IndentStart.Value.ToTwips()) : 0;
            string? styleId = paragraph.StyleId;
            int styleIndent = paragraph._document?.GetStyleIndentationBeforeTwips(styleId) ?? 0;
            int nested = paragraph.IndentStart.HasValue && direct > styleIndent ? GetBoundedBlockquoteDepth(direct - styleIndent) : 0;
            if (paragraph.BuiltInStyleId is "Quote" or "IntenseQuote") {
                return Math.Min(MaximumBlockquoteDepth, 1 + nested);
            }
            return nested;
        }

        private static int GetBoundedBlockquoteDepth(double indentationBefore) {
            double computed = Math.Round(indentationBefore / 720d);
            if (double.IsNaN(computed) || computed <= 0) {
                return 0;
            }

            return computed >= MaximumBlockquoteDepth
                ? MaximumBlockquoteDepth
                : (int)computed;
        }

        private string BuildSafeImageFileName(string? suppliedName, string extension, string? prefix) {
            string normalized = (suppliedName ?? string.Empty).Replace('\\', '/');
            int separator = normalized.LastIndexOf('/');
            if (separator >= 0) {
                normalized = normalized.Substring(separator + 1);
            }

            normalized = Path.GetFileName(normalized);
            var invalid = Path.GetInvalidFileNameChars();
            var safe = new StringBuilder(normalized.Length);
            foreach (char character in normalized) {
                safe.Append(character < ' ' || invalid.Contains(character) ? '_' : character);
            }

            string fileName = safe.ToString().Trim();
            if (string.IsNullOrEmpty(fileName) || fileName == "." || fileName == "..") {
                fileName = Guid.NewGuid().ToString("N");
            }

            if (string.IsNullOrEmpty(Path.GetExtension(fileName))) {
                fileName += extension;
            }

            fileName = prefix + fileName;
            if (_exportedImageFileNames.Add(fileName)) {
                return fileName;
            }

            string baseName = Path.GetFileNameWithoutExtension(fileName);
            string fileExtension = Path.GetExtension(fileName);
            for (int suffix = 2; ; suffix++) {
                string candidate = baseName + "-" + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture) + fileExtension;
                if (_exportedImageFileNames.Add(candidate)) {
                    return candidate;
                }
            }
        }

        private static byte[] ReadEmbeddedImageBytes(WordImage image, WordMarkdownExportOptions options) {
            long maximumBytes = options.MaxEmbeddedImageBytes;
            if (maximumBytes <= 0) {
                throw new ArgumentOutOfRangeException(nameof(options.MaxEmbeddedImageBytes), "MaxEmbeddedImageBytes must be greater than zero.");
            }

            using Stream input = image.OpenRead();
            if (input.CanSeek && input.Length > maximumBytes) {
                throw ImageTooLarge(input.Length, maximumBytes);
            }

            using var output = new MemoryStream();
            var buffer = new byte[81920];
            long total = 0;
            while (true) {
                int read = input.Read(buffer, 0, buffer.Length);
                if (read == 0) break;
                total += read;
                if (total > maximumBytes) {
                    throw ImageTooLarge(total, maximumBytes);
                }
                output.Write(buffer, 0, read);
            }

            return output.ToArray();
        }

        private static OfficeLimitExceededException ImageTooLarge(long bytes, long maximumBytes) =>
            new(OfficeLimitOwners.Word, nameof(WordMarkdownExportOptions.MaxEmbeddedImageBytes), maximumBytes, bytes,
                $"The embedded image exceeds the {maximumBytes}-byte Markdown limit.");

        private static string BuildImageLink(string fileName, WordMarkdownExportOptions options) {
            string prefix = NormalizeMarkdownPath(options.ImagePathPrefix);
            return string.IsNullOrEmpty(prefix) ? EncodeLinkPath(fileName) : prefix + "/" + EncodeLinkPath(fileName);
        }

        /// <summary>Encodes the characters of a file path that would end or change a Markdown link.</summary>
        internal static string EncodeLinkPath(string path) {
            var encoded = new StringBuilder(path.Length);
            foreach (char character in path) {
                if (character <= ' ' || "%()<>[]#?\"".IndexOf(character) >= 0) {
                    encoded.Append('%').Append(((int)character).ToString("X2", System.Globalization.CultureInfo.InvariantCulture));
                } else {
                    encoded.Append(character);
                }
            }
            return encoded.ToString();
        }

        private static void WriteImageFile(WordImage image, string targetPath) {
            OfficeConversionAssets.WriteFile(targetPath, output => {
                using Stream input = image.OpenRead();
                input.CopyTo(output);
            });
        }
    }
}
