using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private static bool TryBuildNativeHeaderFooterParagraphText(WordParagraph paragraph, out string? text, out PdfCore.PdfPageNumberStyle? pageNumberStyle, List<(OfficeXmlNode Run, string Text, bool IsField, OfficeXmlNode SourceChild, PdfCore.PdfPageNumberStyle? FieldStyle)>? serializedRuns = null,
            PdfCore.PdfRunningContentContext? context = null, Dictionary<OfficeXmlNode, OfficeXmlNode>? emptyFields = null) {
            text = null;
            pageNumberStyle = null;
            OfficeXmlNode source = paragraph.Node();
            if (source.IsNone) {
                return false;
            }

            var builder = new StringBuilder();
            var state = new NativeHeaderFooterFieldState {
                Paragraph = paragraph,
                SerializedRuns = serializedRuns,
                Context = context,
                EmptyFields = emptyFields,
                Fields = WordConverterNodes.FieldVisibilityForParagraph(source)
            };
            bool hasFieldToken = ReadNativeHeaderFooterOpenFields(state, source);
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

        /// <summary>
        /// Reads the fields that began in an earlier paragraph and are still open. Returns whether one of them shows a value in place
        /// of its result, which goes on in this paragraph.
        /// </summary>
        private static bool ReadNativeHeaderFooterOpenFields(NativeHeaderFooterFieldState state, OfficeXmlNode paragraph) {
            var open = new Stack<WordComplexFieldRunVisibility.FieldState>();
            for (WordComplexFieldRunVisibility.FieldState? field = state.Fields.CurrentState; field != null; field = field.Parent) open.Push(field);
            foreach (WordComplexFieldRunVisibility.FieldState field in open) {
                string code = ReadNativeHeaderFooterFieldPrefixCode(field.BeginMarker, paragraph);
                if (!field.IsResult) {
                    state.FieldCode.Append(code);
                    return false;
                }
                if (!TryGetNativeHeaderFooterFieldToken(state, field.BeginMarker, code, out _, out _)) continue;
                state.ReplacedField = field.BeginMarker;
                return true;
            }
            return false;
        }

        private static void AppendNativeHeaderFooterElementText(OfficeXmlNode element, StringBuilder builder, NativeHeaderFooterFieldState state, ref PdfCore.PdfPageNumberStyle? pageNumberStyle, ref bool hasConflictingStyles, ref bool hasFieldToken) {
            if (element.IsW("r")) {
                AppendNativeHeaderFooterRunText(element, builder, state, ref pageNumberStyle, ref hasConflictingStyles, ref hasFieldToken);
                return;
            }

            OfficeXmlNode container = element.IsW("hyperlink") ? element : GetNativeInlineContainer(element);
            if (container.Exists) {
                foreach (OfficeXmlNode child in container.Elements()) {
                    AppendNativeHeaderFooterElementText(child, builder, state, ref pageNumberStyle, ref hasConflictingStyles, ref hasFieldToken);
                }

                return;
            }

            if (element.IsW("br")) {
                if (!state.IsShown) return;
                builder.AppendLine();
                state.SerializedRuns?.Add((WordConverterNodes.CreateDetachedRun(state.Paragraph.Node()), Environment.NewLine, false, element, null));
                return;
            }

            if (element.IsW("sdt")) {
                if (state.IsShown && (IsNativeCheckBoxControl(element) ? HasOnlyUnknownNativeSymbols(element) : GetNativeSdtText(element) == null) &&
                    CanProjectNativeInlineContentControl(element)) {
                    // The control stores a value but no text for it.
                    OfficeXmlNode run = element.WChild("sdtContent").ModelDescendants("r").First();
                    if (IsNativeHiddenHeaderFooterRun(run, state.Paragraph)) return;
                    string value = GetNativeContentControlDisplayValue(element);
                    builder.Append(value);
                    state.SerializedRuns?.Add((run, value, false, WordConverterNodes.CreateDetachedPreservedText(value, run), null));
                    return;
                }
                foreach (OfficeXmlNode child in element.WChild("sdtContent").Elements()) {
                    AppendNativeHeaderFooterElementText(child, builder, state, ref pageNumberStyle, ref hasConflictingStyles, ref hasFieldToken);
                }

                return;
            }

            if (element.IsW("fldSimple")) {
                string fieldCode = element.WAttr("instr") ?? string.Empty;
                if (state.IsShown && TryGetNativeHeaderFooterFieldToken(state, element, fieldCode, out string? token, out PdfCore.PdfPageNumberStyle? style)) {
                    hasFieldToken = true;
                    state.Fields.ObserveDescendantRuns(element);
                    OfficeXmlNode[] runs = EnumerateNativeStoryContent(element).Where(node => node.IsW("r")).ToArray();
                    OfficeXmlNode[] resultRuns = runs.Where(run => run.Child(WordXml.W, "t").Exists).ToArray();
                    OfficeXmlNode resultRun = resultRuns.FirstOrDefault(run => !IsNativeHiddenHeaderFooterRun(run, state.Paragraph));
                    if (resultRun.Exists) {
                        AppendNativeHeaderFooterVisibleFieldToken(builder, resultRun, token!, style, state, ref pageNumberStyle, ref hasConflictingStyles);
                    } else if (resultRuns.Length == 0) {
                        // An uncached field still calculates a value using its effective formatting.
                        OfficeXmlNode emptyRun = runs.FirstOrDefault();
                        OfficeXmlNode formatRun = emptyRun.Exists ? emptyRun : WordConverterNodes.CreateDetachedRun(state.Paragraph.Node());
                        bool hidden = IsNativeHiddenHeaderFooterRun(formatRun, state.Paragraph);
                        if (!emptyRun.Exists && state.EmptyFields != null) {
                            emptyRun = formatRun;
                            state.EmptyFields[formatRun] = element;
                        }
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
                    OfficeXmlNode field = state.Fields.BeginMarkerNode();
                    bool wasInCode = state.InShownCode;
                    // A legacy form field shows its state, whatever result it stores.
                    string? formState = fieldCharType == "begin" && state.IsShown ? GetNativeLegacyFormFieldText(child) : null;
                    if (fieldCharType == "begin" && wasInCode) state.FieldCode.Append(NativeNestedFieldSign);
                    state.Fields.Observe(child);
                    if (formState != null) {
                        state.ReplacedField = child;
                        if (hidden) continue;
                        builder.Append(formState);
                        state.SerializedRuns?.Add((run, formState, false, WordConverterNodes.CreateDetachedPreservedText(formState, run), null));
                        continue;
                    }
                    if (fieldCharType == "begin") {
                        // A field in the code of another one, such as a condition, shows nothing of its own.
                        if (wasInCode || !state.InShownCode) continue;
                        state.FieldCode.Clear();
                        state.FieldCodeRun = default;
                    } else if (fieldCharType == "separate" && wasInCode) {
                        if (TryGetNativeHeaderFooterFieldToken(state, field, state.FieldCode.ToString(), out string? token, out PdfCore.PdfPageNumberStyle? style)) {
                            bool visibleResult = TryGetVisibleNativeHeaderFooterFieldResult(child, state.FieldCodeRun, state.Paragraph,
                                ref state.FieldScanWork, out OfficeXmlNode resultRun);
                            if (visibleResult) {
                                builder.Append(token);
                                MergeNativeHeaderFooterPageNumberStyle(ref pageNumberStyle, ref hasConflictingStyles, style);
                                state.SerializedRuns?.Add((resultRun, token!, true, default, style));
                            }
                            hasFieldToken = true;
                            state.ReplacedField = field;
                        }
                    } else if (fieldCharType == "end") {
                        if (field.Exists && field == state.ReplacedField) state.ReplacedField = default;
                        // The separator is optional when a complex field has no cached result.
                        if (wasInCode && TryGetNativeHeaderFooterFieldToken(state, field, state.FieldCode.ToString(),
                            out string? token, out PdfCore.PdfPageNumberStyle? style)) {
                            hasFieldToken = true;
                            if (!hidden) AppendNativeHeaderFooterVisibleFieldToken(builder,
                                GetNativeUncachedFieldResultRun(state.FieldCodeRun, run, state.Paragraph), token!, style, state,
                                ref pageNumberStyle, ref hasConflictingStyles);
                        }
                    }

                    continue;
                }

                if (child.IsW("instrText") || child.IsW("delInstrText")) {
                    if (state.InShownCode) {
                        state.FieldCode.Append(child.InnerText);
                        if (state.FieldCodeRun.IsNone && !string.IsNullOrWhiteSpace(child.InnerText)) state.FieldCodeRun = run;
                    }

                    continue;
                }

                // A recognized field token is emitted at its separator. Cached text is skipped.
                if (!state.IsShown) continue;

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

        /// <summary>
        /// What a field shows on the page being drawn: a page number to fill in, or the text a STYLEREF field finds. A STYLEREF field
        /// that a tracked change removed keeps its stored result.
        /// </summary>
        private static bool TryGetNativeHeaderFooterFieldToken(NativeHeaderFooterFieldState state, OfficeXmlNode field, string fieldCode, out string? token, out PdfCore.PdfPageNumberStyle? style) {
            style = null;
            token = state.Context is { } context && !field.Ancestors().Any(IsNativeRemovedContent) ? CurrentNativeStyleReferences?.Resolve(fieldCode, context) : null;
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
            /// <summary>The fields open at the content being read.</summary>
            public WordComplexFieldRunVisibility Fields { get; set; } = null!;
            /// <summary>The begin mark of the open field that shows a value or state in place of its result and all fields in it.</summary>
            public OfficeXmlNode ReplacedField { get; set; }
            /// <summary>Whether content is drawn: it is not the code of a field, nor a result that is replaced.</summary>
            public bool IsShown => ReplacedField.IsNone && Fields.IsVisible;
            /// <summary>Whether text is the code of a field that itself is shown.</summary>
            public bool InShownCode => ReplacedField.IsNone && Fields.CurrentState is { IsResult: false, HiddenCount: 1 };
            /// <summary>The page being drawn, or null when only the story's own text is read.</summary>
            public PdfCore.PdfRunningContentContext? Context { get; set; }
            /// <summary>Fills in the page numbers of a field while a page is drawn. The text a STYLEREF field finds can look like one and stays.</summary>
            public string ShowPageTokens(string token, PdfCore.PdfPageNumberStyle? style) =>
                Context == null ? token : FormatNativeRunningPageTokens(token, Context, style);
            public int FieldScanWork;
            public List<(OfficeXmlNode Run, string Text, bool IsField, OfficeXmlNode SourceChild, PdfCore.PdfPageNumberStyle? FieldStyle)>? SerializedRuns { get; set; }
            /// <summary>The simple fields that hold no run, by the run that stands in for their formatting.</summary>
            public Dictionary<OfficeXmlNode, OfficeXmlNode>? EmptyFields { get; set; }
            public StringBuilder FieldCode { get; } = new StringBuilder();
            /// <summary>The run holding the current field's code; a result Word has not stored yet takes its formatting.</summary>
            public OfficeXmlNode FieldCodeRun { get; set; }
        }

    }
}
