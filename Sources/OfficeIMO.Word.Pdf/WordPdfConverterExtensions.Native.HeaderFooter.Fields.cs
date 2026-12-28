using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private static bool TryBuildNativeHeaderFooterParagraphText(WordParagraph paragraph, out string? text, out PdfCore.PdfPageNumberStyle? pageNumberStyle, List<(OfficeXmlNode Run, string Text, bool IsField, OfficeXmlNode SourceChild, PdfCore.PdfPageNumberStyle? FieldStyle)>? serializedRuns = null,
            PdfCore.PdfRunningContentContext? context = null) {
            text = null;
            pageNumberStyle = null;
            OfficeXmlNode source = paragraph.Node();
            if (source.IsNone) {
                return false;
            }

            var builder = new StringBuilder();
            WordComplexFieldRunVisibility prefix = WordConverterNodes.FieldVisibilityForParagraph(source);
            var state = new NativeHeaderFooterFieldState {
                Paragraph = paragraph,
                SerializedRuns = serializedRuns,
                Context = context,
                CollectingFieldCode = prefix.HasOpenField && !prefix.IsVisible,
                SkippingFieldResult = prefix.HasOpenField && prefix.IsVisible
            };
            string prefixCode = ReadNativeHeaderFooterFieldPrefixCode(prefix.BeginMarkerNode(), source);
            if (state.CollectingFieldCode) state.FieldCode.Append(prefixCode);
            bool hasFieldToken = state.SkippingFieldResult && TryGetNativeHeaderFooterFieldToken(state, prefixCode, out _, out _);
            bool hasConflictingStyles = false;
            foreach (OfficeXmlNode element in source.Elements()) {
                AppendNativeHeaderFooterElementText(element, builder, state, ref pageNumberStyle, ref hasConflictingStyles, ref hasFieldToken);
            }

            if (!hasFieldToken) {
                pageNumberStyle = null;
                return false;
            }

            text = builder.ToString();
            // A recognized but hidden field must not reach the field-only fallback.
            return true;
        }

        private static void AppendNativeHeaderFooterElementText(OfficeXmlNode element, StringBuilder builder, NativeHeaderFooterFieldState state, ref PdfCore.PdfPageNumberStyle? pageNumberStyle, ref bool hasConflictingStyles, ref bool hasFieldToken) {
            if (element.IsW("r")) {
                AppendNativeHeaderFooterRunText(element, builder, state, ref pageNumberStyle, ref hasConflictingStyles, ref hasFieldToken);
                return;
            }

            if (element.IsW("hyperlink") || IsNativeInlineWrapper(element) || GetNativeVisibleRevisionContainer(element).Exists) {
                foreach (OfficeXmlNode child in element.Elements()) {
                    AppendNativeHeaderFooterElementText(child, builder, state, ref pageNumberStyle, ref hasConflictingStyles, ref hasFieldToken);
                }

                return;
            }

            if (element.IsW("br")) {
                if (state.CollectingFieldCode || state.SkippingFieldResult || state.FormFieldDepth > 0) return;
                builder.AppendLine();
                state.SerializedRuns?.Add((WordConverterNodes.CreateDetachedRun(state.Paragraph.Node()), Environment.NewLine, false, element, null));
                return;
            }

            if (element.IsW("sdt")) {
                if (!state.CollectingFieldCode && !state.SkippingFieldResult && state.FormFieldDepth == 0 && IsNativeSimpleTextContentControl(element) &&
                    !element.HasDescendant(WordXml.W, "fldChar") && TryGetNativeReplacingPropertyValue(state.Paragraph._document, element, out string? value)) {
                    OfficeXmlNode valueRun = CreateNativeResolvedSdtRun(state.Paragraph.Node(), element, value!);
                    AppendNativeHeaderFooterRunText(valueRun, builder, state, ref pageNumberStyle, ref hasConflictingStyles, ref hasFieldToken);
                    return;
                }
                foreach (OfficeXmlNode child in element.WChild("sdtContent").Elements()) {
                    AppendNativeHeaderFooterElementText(child, builder, state, ref pageNumberStyle, ref hasConflictingStyles, ref hasFieldToken);
                }

                return;
            }

            if (element.IsW("fldSimple")) {
                if (state.CollectingFieldCode || state.SkippingFieldResult || state.FormFieldDepth > 0) return;
                string fieldCode = element.WAttr("instr") ?? string.Empty;
                if (TryGetNativeHeaderFooterFieldToken(state, fieldCode, out string? token, out PdfCore.PdfPageNumberStyle? style)) {
                    hasFieldToken = true;
                    OfficeXmlNode[] resultRuns = element.ModelDescendants("r").Where(run => run.Child(WordXml.W, "t").Exists).ToArray();
                    OfficeXmlNode resultRun = resultRuns.FirstOrDefault(run => !IsNativeHiddenHeaderFooterRun(run, state.Paragraph));
                    if (resultRun.Exists) {
                        AppendNativeHeaderFooterVisibleFieldToken(builder, resultRun, token!, style, state, ref pageNumberStyle, ref hasConflictingStyles);
                    } else if (resultRuns.Length == 0) {
                        // An uncached field still calculates a value using its effective formatting.
                        OfficeXmlNode emptyRun = element.ModelDescendants("r").FirstOrDefault();
                        bool hidden = IsNativeHiddenHeaderFooterRun(emptyRun.Exists ? emptyRun : WordConverterNodes.CreateDetachedRun(state.Paragraph.Node()), state.Paragraph);
                        if (!hidden) AppendNativeHeaderFooterVisibleFieldToken(builder, emptyRun, token!, style, state, ref pageNumberStyle, ref hasConflictingStyles);
                    }
                    return;
                }

                foreach (OfficeXmlNode child in element.Elements()) {
                    AppendNativeHeaderFooterElementText(child, builder, state, ref pageNumberStyle, ref hasConflictingStyles, ref hasFieldToken);
                }
            }
        }

        private static void AppendNativeHeaderFooterRunText(OfficeXmlNode run, StringBuilder builder, NativeHeaderFooterFieldState state, ref PdfCore.PdfPageNumberStyle? pageNumberStyle, ref bool hasConflictingStyles, ref bool hasFieldToken) {
            WordParagraph sourceRun = state.Paragraph._document.RunView(state.Paragraph.Node(), run);
            bool hidden = IsNativeHiddenTextRun(sourceRun, state.Paragraph);

            foreach (OfficeXmlNode child in run.Elements()) {
                if (child.IsW("fldChar")) {
                    string? fieldCharType = child.WAttr("fldCharType");
                    if (state.FormFieldDepth > 0) {
                        if (fieldCharType == "begin") state.FormFieldDepth++;
                        else if (fieldCharType == "end") state.FormFieldDepth--;
                        continue;
                    }
                    // A legacy form field shows its state, whatever result it stores.
                    if (!state.CollectingFieldCode && !state.SkippingFieldResult && GetNativeLegacyFormFieldText(child) is { } formState) {
                        state.FormFieldDepth = 1;
                        if (hidden) continue;
                        builder.Append(formState);
                        state.SerializedRuns?.Add((run, formState, false, WordConverterNodes.CreateDetachedPreservedText(formState, run), null));
                        continue;
                    }
                    // A field in the code of another one, such as a condition, shows nothing of its own.
                    if (state.CollectingFieldCode && (state.CodeFieldDepth > 0 || fieldCharType == "begin")) {
                        if (fieldCharType == "begin") state.CodeFieldDepth++;
                        else if (fieldCharType == "end") state.CodeFieldDepth--;
                        continue;
                    }
                    if (fieldCharType == "begin") {
                        state.CollectingFieldCode = true;
                        state.SkippingFieldResult = false;
                        state.FieldCode.Clear();
                        state.FieldCodeRun = default;
                    } else if (fieldCharType == "separate") {
                        if (TryGetNativeHeaderFooterFieldToken(state, state.FieldCode.ToString(), out string? token, out PdfCore.PdfPageNumberStyle? style)) {
                            bool visibleResult = TryGetVisibleNativeHeaderFooterFieldResult(child, state.FieldCodeRun, state.Paragraph,
                                ref state.FieldScanWork, out OfficeXmlNode resultRun);
                            if (visibleResult) {
                                builder.Append(token);
                                MergeNativeHeaderFooterPageNumberStyle(ref pageNumberStyle, ref hasConflictingStyles, style);
                                state.SerializedRuns?.Add((resultRun, token!, true, default, style));
                            }
                            hasFieldToken = true;
                            state.SkippingFieldResult = true;
                        }

                        state.CollectingFieldCode = false;
                    } else if (fieldCharType == "end") {
                        // The separator is optional when a complex field has no cached result.
                        if (state.CollectingFieldCode && TryGetNativeHeaderFooterFieldToken(state, state.FieldCode.ToString(),
                            out string? token, out PdfCore.PdfPageNumberStyle? style)) {
                            hasFieldToken = true;
                            if (!hidden) AppendNativeHeaderFooterVisibleFieldToken(builder,
                                GetNativeUncachedFieldResultRun(state.FieldCodeRun, run, state.Paragraph), token!, style, state,
                                ref pageNumberStyle, ref hasConflictingStyles);
                        }
                        state.CollectingFieldCode = false;
                        state.SkippingFieldResult = false;
                        state.FieldCode.Clear();
                    }

                    continue;
                }

                if (child.IsW("instrText") || child.IsW("delInstrText")) {
                    if (state.CollectingFieldCode && state.CodeFieldDepth == 0) {
                        state.FieldCode.Append(child.InnerText);
                        if (state.FieldCodeRun.IsNone && !string.IsNullOrWhiteSpace(child.InnerText)) state.FieldCodeRun = run;
                    }

                    continue;
                }

                if (state.CollectingFieldCode || state.SkippingFieldResult || state.FormFieldDepth > 0) {
                    // A recognized field token is emitted at its separator. Cached text is skipped.
                    continue;
                }

                if (child.IsW("pgNum")) {
                    hasFieldToken = true;
                    if (!hidden) AppendNativeHeaderFooterVisibleFieldToken(builder, run, state.ShowPageTokens("{page}", null), null, state,
                        ref pageNumberStyle, ref hasConflictingStyles);
                    continue;
                }

                if (hidden) continue;
                if (child.IsW("ruby")) {
                    foreach ((OfficeXmlNode baseRun, _) in EnumerateNativeRubyBaseRuns(child.WChild("rubyBase"), default))
                        AppendNativeHeaderFooterRunText(baseRun, builder, state, ref pageNumberStyle, ref hasConflictingStyles, ref hasFieldToken);
                } else if (child.IsW("t")) {
                    string sourceText = WordXml.VisibleText(child);
                    string visibleText = ApplyNativeTextTransform(sourceText, sourceRun, state.Paragraph);
                    builder.Append(visibleText);
                    // Keep source case until styled replacement segmentation has
                    // distinguished original capitals from synthetic small caps.
                    state.SerializedRuns?.Add((run, sourceText, false, child, null));
                } else if (child.IsW("delText")) {
                    // Only reached inside a deletion that the markup view shows.
                    builder.Append(ApplyNativeTextTransform(child.InnerText, sourceRun, state.Paragraph));
                    state.SerializedRuns?.Add((run, child.InnerText, false,
                        WordConverterNodes.CreateDetachedPreservedText(child.InnerText, run), null));
                } else if (child.IsW("tab") || child.IsW("ptab")) {
                    builder.Append('\t');
                    state.SerializedRuns?.Add((run, "\t", false, child, null));
                } else if (child.IsW("br") || child.IsW("cr")) {
                    builder.AppendLine();
                    state.SerializedRuns?.Add((run, Environment.NewLine, false, child, null));
                } else if (GetNativeInlineGlyphText(child) is { Length: > 0 } glyph) {
                    builder.Append(glyph);
                    state.SerializedRuns?.Add((run, glyph, false, child, null));
                } else if (child.IsW("drawing") || child.IsW("pict") || child.IsW("object") || child.Is(WordXml.Mc, "AlternateContent")) {
                    string drawingText = WordXml.VisibleText(child);
                    builder.Append(drawingText);
                    state.SerializedRuns?.Add((run, drawingText, false, child, null));
                }
            }
        }

        private static bool IsNativeHiddenHeaderFooterRun(OfficeXmlNode run, WordParagraph paragraph) =>
            IsNativeHiddenTextRun(paragraph._document.RunView(paragraph.Node(), run), paragraph);

        private static void AppendNativeHeaderFooterVisibleFieldToken(StringBuilder builder, OfficeXmlNode run, string token,
            PdfCore.PdfPageNumberStyle? style, NativeHeaderFooterFieldState state,
            ref PdfCore.PdfPageNumberStyle? pageNumberStyle, ref bool hasConflictingStyles) {
            builder.Append(token);
            state.SerializedRuns?.Add((run.Exists ? run : WordConverterNodes.CreateDetachedRun(state.Paragraph.Node()), token, true, default, style));
            MergeNativeHeaderFooterPageNumberStyle(ref pageNumberStyle, ref hasConflictingStyles, style);
        }

        private static bool TryGetNativeHeaderFooterFieldToken(WordParagraph paragraph, out string? token, out PdfCore.PdfPageNumberStyle? style) {
            token = null;
            style = null;
            WordField? field = paragraph.Field;
            if (field?.FieldType == WordFieldType.Page) {
                token = "{page}";
                style = MapNativePageNumberFieldStyle(field.Field);
                return true;
            }

            if (field?.FieldType == WordFieldType.NumPages) {
                token = "{documentpages}";
                style = MapNativePageNumberFieldStyle(field.Field);
                return true;
            }

            if (field?.FieldType == WordFieldType.SectionPages) {
                token = "{sectionpages}";
                style = MapNativePageNumberFieldStyle(field.Field);
                return true;
            }

            return false;
        }

        /// <summary>What a field shows on the page being drawn: a page number to fill in, or the text a STYLEREF field finds.</summary>
        private static bool TryGetNativeHeaderFooterFieldToken(NativeHeaderFooterFieldState state, string fieldCode, out string? token, out PdfCore.PdfPageNumberStyle? style) {
            style = null;
            token = state.Context is { } context ? CurrentNativeStyleReferences?.Resolve(fieldCode, context) : null;
            if (token != null) return true;
            if (!TryGetNativeHeaderFooterFieldToken(fieldCode, out token, out style)) return false;
            token = state.ShowPageTokens(token!, style);
            return true;
        }

        private static bool TryGetNativeHeaderFooterFieldToken(string fieldCode, out string? token, out PdfCore.PdfPageNumberStyle? style) {
            token = null;
            style = null;
            string trimmed = fieldCode.Trim();
            if (trimmed.Length == 0) {
                return false;
            }

            int end = 0;
            while (end < trimmed.Length && !char.IsWhiteSpace(trimmed[end])) {
                end++;
            }

            string fieldType = trimmed.Substring(0, end);
            if (string.Equals(fieldType, "PAGE", StringComparison.OrdinalIgnoreCase)) {
                token = "{page}";
                style = MapNativePageNumberFieldStyle(trimmed);
                return true;
            }

            if (string.Equals(fieldType, "NUMPAGES", StringComparison.OrdinalIgnoreCase)) {
                token = "{documentpages}";
                style = MapNativePageNumberFieldStyle(trimmed);
                return true;
            }

            if (string.Equals(fieldType, "SECTIONPAGES", StringComparison.OrdinalIgnoreCase)) {
                token = "{sectionpages}";
                style = MapNativePageNumberFieldStyle(trimmed);
                return true;
            }

            return false;
        }

        private static readonly Regex NativeFieldFormatSwitch = new(@"\\\*\s*(\w+)", RegexOptions.CultureInvariant);

        private static PdfCore.PdfPageNumberStyle? MapNativePageNumberFieldStyle(string fieldCode) {
            TryMapNativePageNumberFieldStyle(fieldCode, out PdfCore.PdfPageNumberStyle? style);
            return style;
        }

        /// <summary>
        /// The style that the format switches of a page number field ask for, or null for the one of the page. False when a switch asks for
        /// something that is not a number style, such as the number in words.
        /// </summary>
        private static bool TryMapNativePageNumberFieldStyle(string fieldCode, out PdfCore.PdfPageNumberStyle? style) {
            style = null;
            bool known = true;
            foreach (Match match in NativeFieldFormatSwitch.Matches(fieldCode)) {
                string format = match.Groups[1].Value;
                // The first letter of the switch decides about capitals, and the last switch counts.
                bool capitals = char.IsUpper(format[0]);
                switch (format.ToUpperInvariant()) {
                    case "MERGEFORMAT" or "CHARFORMAT": break;
                    case "ARABIC": style = PdfCore.PdfPageNumberStyle.Arabic; break;
                    case "ROMAN": style = capitals ? PdfCore.PdfPageNumberStyle.UpperRoman : PdfCore.PdfPageNumberStyle.LowerRoman; break;
                    case "ALPHABETIC": style = capitals ? PdfCore.PdfPageNumberStyle.UpperLetter : PdfCore.PdfPageNumberStyle.LowerLetter; break;
                    // The names that OfficeIMO writes for letters.
                    case "ALPHABETICAL": style = format == "ALPHABETICAL" ? PdfCore.PdfPageNumberStyle.UpperLetter : PdfCore.PdfPageNumberStyle.LowerLetter; break;
                    default: known = false; break;
                }
            }
            return known;
        }

        private static void MergeNativeHeaderFooterPageNumberStyle(ref PdfCore.PdfPageNumberStyle? current, ref bool hasConflict, PdfCore.PdfPageNumberStyle? candidate) {
            if (!candidate.HasValue || hasConflict) {
                return;
            }

            if (current.HasValue && current.Value != candidate.Value) {
                current = null;
                hasConflict = true;
                return;
            }

            current = candidate.Value;
        }

        private sealed class NativeHeaderFooterFieldState {
            public WordParagraph Paragraph { get; set; } = null!;
            public bool CollectingFieldCode { get; set; }
            public bool SkippingFieldResult { get; set; }
            /// <summary>The page being drawn, or null when only the story's own text is read.</summary>
            public PdfCore.PdfRunningContentContext? Context { get; set; }
            /// <summary>Fills in the page numbers of a field while a page is drawn. The text a STYLEREF field finds can look like one and stays.</summary>
            public string ShowPageTokens(string token, PdfCore.PdfPageNumberStyle? style) =>
                Context == null ? token : FormatNativeRunningPageTokens(token, Context, style);
            /// <summary>How many fields are open inside the code of the current one.</summary>
            public int CodeFieldDepth { get; set; }
            /// <summary>How many fields are open, counted from a legacy form field that shows its state in place of its result.</summary>
            public int FormFieldDepth { get; set; }
            public int FieldScanWork;
            public List<(OfficeXmlNode Run, string Text, bool IsField, OfficeXmlNode SourceChild, PdfCore.PdfPageNumberStyle? FieldStyle)>? SerializedRuns { get; set; }
            public StringBuilder FieldCode { get; } = new StringBuilder();
            /// <summary>The run holding the current field's code; a result Word has not stored yet takes its formatting.</summary>
            public OfficeXmlNode FieldCodeRun { get; set; }
        }

    }
}
