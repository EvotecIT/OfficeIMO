using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    private static bool CanProjectNativeInlineContentControl(OfficeXmlNode control) =>
        (IsNativeCheckBoxControl(control) || IsNativeSupportedFormFieldContentControl(control)) &&
        control.WChild("sdtContent").ModelDescendants("r").Any() &&
        !control.HasDescendant(WordXml.W, "fldChar") && !control.HasDescendant(WordXml.M, "oMath") &&
        (IsNativeCheckBoxControl(control)
            ? GetNativeSdtText(control) != null || HasNativeSymbol(control)
            : !string.IsNullOrEmpty(GetNativeContentControlDisplayValue(control)));

    /// <summary>Whether the control holds a <c>w:sym</c>, which is how Word stores a check box of a symbol font such as Wingdings.</summary>
    private static bool HasNativeSymbol(OfficeXmlNode control) => control.WChild("sdtContent").HasDescendant(WordXml.W, "sym");

    /// <summary>Whether a check box shows only symbols without a known character. It is drawn with the usual box for its state.</summary>
    private static bool HasOnlyUnknownNativeSymbols(OfficeXmlNode checkBox) =>
        GetNativeSdtText(checkBox) == null && HasNativeSymbol(checkBox) &&
        !checkBox.WChild("sdtContent").Descendants(WordXml.W, "sym").Any(symbol => TryMapNativeSymbol(symbol, out _));

    private static string GetNativeContentControlDisplayValue(OfficeXmlNode control) {
        OfficeXmlNode sdtRun = control;
        string? cached = GetNativeSdtText(sdtRun);
        if (!string.IsNullOrEmpty(cached)) return cached!;
        if (IsNativeCheckBoxControl(sdtRun)) return IsNativeCheckBoxChecked(sdtRun) ? NativeCheckedBoxGlyph : NativeUncheckedBoxGlyph;
        if (IsNativeDatePickerControl(sdtRun)) return GetNativeDatePickerValue(sdtRun);
        return GetNativeChoiceFieldValue(sdtRun, GetNativeChoiceFieldOptions(sdtRun)) ?? string.Empty;
    }


    /// <summary>The title of a content control, which names its field to readers and assistive technology.</summary>
    private static string? GetNativeControlTitle(OfficeXmlNode control) =>
        control.WChild("sdtPr").WChild("alias").WVal()?.Trim() is { Length: > 0 } title ? title : null;

    private static PdfCore.PdfFormFieldStyle? CreateNativeControlFieldStyle(OfficeXmlNode control) =>
        GetNativeControlTitle(control) is { } title ? new PdfCore.PdfFormFieldStyle { AlternateName = title } : null;

    /// <summary>The inline content controls enclosing <paramref name="element"/>, nearest first.</summary>
    private static IEnumerable<OfficeXmlNode> GetNativeAncestorSdtRuns(OfficeXmlNode element) =>
        element.Ancestors().Where(WordXml.IsRunContentControl);

    private static IEnumerable<string> GetNativeCheckBoxAppearanceFontFamilies(WordParagraph paragraph) {
        foreach (OfficeXmlNode control in GetNativeCheckBoxControls(paragraph)
            .Where(CanProjectNativeInlineContentControl)) {
            OfficeXmlNode properties = control.WChild("sdtPr").Child(WordXml.W14, "checkbox");
            string? checkedFont = properties.Child(WordXml.W14, "checkedState").Attr(WordXml.W14, "font");
            string? uncheckedFont = properties.Child(WordXml.W14, "uncheckedState").Attr(WordXml.W14, "font");
            if (!string.IsNullOrWhiteSpace(checkedFont)) yield return checkedFont!;
            if (!string.IsNullOrWhiteSpace(uncheckedFont)) yield return uncheckedFont!;
        }
    }

    // The source run remains attached to the SDT so ordering, visibility and
    // formatting still use the original document. Only absent cached text needs
    // a view containing the control's current logical value.
    private static WordParagraph CreateNativeInlineControlFallbackRun(WordParagraph paragraph, OfficeXmlNode control,
        OfficeXmlNode hyperlink) {
        OfficeXmlNode source = control.WChild("sdtContent").ModelDescendants("r").First();
        return paragraph._document.RunView(paragraph.Node(), source, hyperlink,
            CreateNativeResolvedSdtRun(paragraph.Node(), control, GetNativeContentControlDisplayValue(control)));
    }

    /// <summary>
    /// The runs of the form controls in a paragraph with an equation, by the nearest control around them. Each control and each symbol
    /// there is one segment of the paragraph's content.
    /// </summary>
    private sealed class NativeEquationControlRuns {
        private readonly WordParagraph _paragraph;
        private readonly NativeDocumentDefaults _defaults;
        private Dictionary<OfficeXmlNode, List<WordParagraph>>? _runs;

        internal NativeEquationControlRuns(WordParagraph paragraph, NativeDocumentDefaults defaults) {
            _paragraph = paragraph;
            _defaults = defaults;
        }

        /// <summary>The visible runs of a segment that is a control or a symbol, or null for other content.</summary>
        internal IReadOnlyList<WordParagraph>? Find(WordEquationContentSegment segment, WordParagraph source) {
            OfficeXmlNode artifact = segment.ArtifactElement;
            if (artifact.IsW("sym")) return ProjectNativeSymbolRun(CreateNativeRunContentView(source, new[] { artifact }));
            bool lineBreak = artifact.IsW("br") && artifact.WAttr("type") is null or "textWrapping" || artifact.IsW("cr");
            if (!lineBreak && !artifact.IsW("sdt")) return null;
            if (_runs == null) {
                _runs = new Dictionary<OfficeXmlNode, List<WordParagraph>>();
                List<WordParagraph> runs = _defaults.RunningContentContext == null
                    ? GetNativeRuns(_paragraph, includeInlineContentControls: true)
                    : GetNativeRunningContentRuns(_paragraph, _defaults.RunningContentContext);
                foreach (WordParagraph run in runs) {
                    // The markup view draws a copy of a tracked run, which stands in no control.
                    OfficeXmlNode origin = CurrentNativeReviewMarkup?.GetRevisionSource(run.RunNode()) is { Exists: true } tracked ? tracked : run.RunNode();
                    OfficeXmlNode control = GetNativeAncestorSdtRuns(origin).FirstOrDefault(IsFormControl);
                    if (control.IsNone || IsNativeHiddenTextRun(run, _paragraph)) continue;
                    if (!_runs.TryGetValue(control, out List<WordParagraph>? own)) _runs.Add(control, own = new List<WordParagraph>());
                    own.Add(run);
                }
            }
            // The runs of a control bring its line breaks along, which are segments of their own as well.
            if (lineBreak) {
                OfficeXmlNode control = GetNativeAncestorSdtRuns(artifact).FirstOrDefault(IsFormControl);
                return control.Exists && _runs.ContainsKey(control) ? Array.Empty<WordParagraph>() : null;
            }
            return _runs.TryGetValue(artifact, out List<WordParagraph>? found) ? found : Array.Empty<WordParagraph>();
        }

        private static bool IsFormControl(OfficeXmlNode control) => IsNativeCheckBoxControl(control) || IsNativeDatePickerControl(control) ||
            control.WChild("sdtPr").WChild("dropDownList").Exists || control.WChild("sdtPr").WChild("comboBox").Exists;
    }

    private sealed class NativeInlineContentControlProjection {
        private readonly Dictionary<OfficeXmlNode, PdfCore.PdfInlineFormField> _fields = new();
        private readonly HashSet<OfficeXmlNode> _paintedCheckBoxes = new();
        private readonly Dictionary<OfficeXmlNode, bool> _staticBackgroundControls = new();
        private readonly bool _tableCell;

        internal NativeInlineContentControlProjection(bool tableCell) => _tableCell = tableCell;

        internal bool TryCreateRuns(WordParagraph run, NativeTableStyleDefaults tableStyleDefaults,
            NativeDocumentDefaults nativeDefaults, NativeFontMap? fontMap,
            IReadOnlyList<WordTabStop> tabStops, ref int tabIndex, out IReadOnlyList<PdfCore.PdfTextRun> result) {
            result = Array.Empty<PdfCore.PdfTextRun>();
            OfficeXmlNode control = GetNativeAncestorSdtRuns(run.RunNode()).FirstOrDefault(CanProjectNativeInlineContentControl);
            if (control.IsNone) return false;
            Dictionary<OfficeXmlNode, PdfCore.PdfInlineFormField>? runningFields = nativeDefaults.RunningContentContext == null ? null
                : NativeContentControlNameState.Value?.RunningFields;
            if (nativeDefaults.RunningContentContext != null && runningFields == null) return false;
            OfficeXmlNode sdtRun = control;
            if (!_staticBackgroundControls.TryGetValue(control, out bool staticBackground)) {
                // PDF widgets paint above page text. A run background belongs
                // beneath that text and can overlap neighboring glyphs. Keep
                // the whole source control in ordinary paragraph paint rather
                // than moving only part of its cache into an overlay widget.
                staticBackground = control.WChild("sdtContent").ModelDescendants("r").Any(source => {
                    WordParagraph candidate = run._document.RunView(run.Node(), source);
                    return !IsNativeHiddenTextRun(candidate) && ResolveNativeTextRunStyle(candidate,
                        tableRunStyleDefaults: tableStyleDefaults.RunStyle, nativeDefaults: nativeDefaults,
                        nativeFontMap: fontMap).BackgroundColor.HasValue;
                });
                _staticBackgroundControls.Add(control, staticBackground);
                if (staticBackground) fontMap?.ReportInlineControlStaticBackground(
                    GetNativeContentControlFieldName(sdtRun, _staticBackgroundControls.Count - 1, "ContentControl"));
            }
            if (staticBackground) return false;
            NativeResolvedTextStyle style = ResolveNativeTextRunStyle(run, tableRunStyleDefaults: tableStyleDefaults.RunStyle,
                nativeDefaults: nativeDefaults, nativeFontMap: fontMap);
            double size = style.EffectiveFontSize;

            if (IsNativeCheckBoxControl(sdtRun)) {
                // Spaces around the box are text. They show the box only when the control holds nothing else.
                if (string.IsNullOrWhiteSpace(run.Text) && (GetNativeSdtText(control) != null || HasNativeSymbol(control) && !HasOnlyUnknownNativeSymbols(control)))
                    return false;
                if (!_paintedCheckBoxes.Add(control)) return true;
                string glyph = run.Text;
                NativeResolvedTextStyle glyphStyle = style;
                MapNativeSymbolFontText(ref glyph, ref glyphStyle, run, fontMap);
                PdfCore.PdfTextRun measured = CreateNativeCellTextRun(glyph, run,
                    tableStyleDefaults, nativeDefaults, fontMap, glyphStyle);
                PdfCore.PdfWriter.PositionedTextBoxMeasurement? box = fontMap?.MeasureTextBox(measured);
                bool isChecked = IsNativeCheckBoxChecked(sdtRun);
                PdfCore.PdfTextRun? cachedAppearance = box == null ? null : measured;
                PdfCore.PdfTextRun? otherAppearance = CreateCheckBoxStateAppearance(control, !isChecked, run,
                    tableStyleDefaults, nativeDefaults, fontMap);
                if (runningFields == null || !runningFields.TryGetValue(control, out PdfCore.PdfInlineFormField? checkBoxField)) {
                    checkBoxField = CreateField(control, size, style.Color,
                        isChecked ? cachedAppearance : otherAppearance,
                        isChecked ? otherAppearance : cachedAppearance);
                    runningFields?.Add(control, checkBoxField);
                }
                _fields.Add(control, checkBoxField);
                if (cachedAppearance == null) fontMap?.ReportCheckBoxAppearanceFallback(checkBoxField.Field.Name, isChecked);
                if (otherAppearance == null) fontMap?.ReportCheckBoxAppearanceFallback(checkBoxField.Field.Name, !isChecked);
                double width = box?.Width ?? size;
                if (width <= 0D || double.IsNaN(width) || double.IsInfinity(width)) width = size;
                double height = box?.Ascent + box?.Descent ?? size;
                double baselineOffset = -(box?.Descent ?? 0D);
                result = new[] { PdfCore.PdfTextRun.Inline(new PdfCore.PdfInlineFormWidget(checkBoxField, width, height,
                    baselineOffset, sourceRun: measured)) };
                return true;
            }

            if (!_fields.TryGetValue(control, out PdfCore.PdfInlineFormField? field)) {
                if (runningFields == null || !runningFields.TryGetValue(control, out field)) {
                    field = CreateField(control, size, style.Color);
                    runningFields?.Add(control, field);
                }
                _fields.Add(control, field);
            }

            var textRuns = new List<PdfCore.PdfTextRun>();
            AddNativeCasedCellTextRuns(textRuns, run.Text, run, tableStyleDefaults, nativeDefaults,
                fontMap, tabStops, ref tabIndex, run.IsHyperlink ? run.Hyperlink : null);
            result = textRuns.Select(textRun => textRun.WithFormField(field)).ToArray();
            return true;
        }

        private static PdfCore.PdfTextRun? CreateCheckBoxStateAppearance(OfficeXmlNode control, bool isChecked,
            WordParagraph source, NativeTableStyleDefaults tableStyleDefaults,
            NativeDocumentDefaults nativeDefaults, NativeFontMap? fontMap) {
            OfficeXmlNode properties = control.WChild("sdtPr").Child(WordXml.W14, "checkbox");
            OfficeXmlNode checkedState = properties.Child(WordXml.W14, "checkedState");
            OfficeXmlNode uncheckedState = properties.Child(WordXml.W14, "uncheckedState");
            string? value = isChecked ? checkedState.Attr(WordXml.W14, "val") : uncheckedState.Attr(WordXml.W14, "val");
            if (!int.TryParse(value, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out int scalar) ||
                scalar <= 0 || scalar > 0x10FFFF || scalar is >= 0xD800 and <= 0xDFFF) return null;
            string? font = isChecked ? checkedState.Attr(WordXml.W14, "font") : uncheckedState.Attr(WordXml.W14, "font");
            OfficeXmlNode paragraph = source.Node();
            OfficeXmlNode runElement = paragraph.CreateElement(WordXml.W, "r");
            OfficeXmlNode sourceProperties = GetNativeRunProperties(source);
            OfficeXmlNode runProperties = runElement.Append(sourceProperties.Exists
                ? sourceProperties.Clone() : runElement.CreateElement(WordXml.W, "rPr"));
            if (!string.IsNullOrWhiteSpace(font)) {
                OfficeXmlNode fonts = WordXmlEdits.ReplaceChild(runProperties, "rFonts", WRPrView.Order);
                fonts.SetAttribute(WordXml.W, "ascii", font);
                fonts.SetAttribute(WordXml.W, "hAnsi", font);
                fonts.SetAttribute(WordXml.W, "eastAsia", font);
                fonts.SetAttribute(WordXml.W, "cs", font);
            }
            string glyph = char.ConvertFromUtf32(scalar);
            // The code of a symbol font stands for another character, as in a w:sym.
            bool isSymbol = IsNativeSymbolFont(NormalizeNativeFontName(font));
            OfficeXmlNode text = runElement.CreateElement(WordXml.W, isSymbol ? "sym" : "t");
            if (isSymbol) {
                text.SetAttribute(WordXml.W, "font", font);
                text.SetAttribute(WordXml.W, "char", value);
            } else text.SetInnerText(glyph);
            runElement.Append(text);
            WordParagraph run = source._document.RunView(paragraph, runElement);
            if (isSymbol) {
                run = ProjectNativeSymbolRun(run)[0];
                glyph = run.Text;
                if (string.IsNullOrEmpty(glyph)) return null;
            }
            NativeResolvedTextStyle style = ResolveNativeTextRunStyle(run, tableRunStyleDefaults: tableStyleDefaults.RunStyle,
                nativeDefaults: nativeDefaults, nativeFontMap: fontMap);
            if (isSymbol) MapNativeSymbolFontText(ref glyph, ref style, run, fontMap);
            PdfCore.PdfTextRun appearance = CreateNativeCellTextRun(glyph, run,
                tableStyleDefaults, nativeDefaults, fontMap, style);
            return fontMap?.MeasureTextBox(appearance) == null ? null : appearance;
        }

        private PdfCore.PdfInlineFormField CreateField(OfficeXmlNode control, double fontSize, global::OfficeIMO.OfficeColor? color,
            PdfCore.PdfTextRun? checkedAppearanceRun = null, PdfCore.PdfTextRun? uncheckedAppearanceRun = null) {
            OfficeXmlNode sdtRun = control;
            var style = new PdfCore.PdfFormFieldStyle {
                BorderWidth = global::OfficeIMO.OfficeLength.Points(0D), BorderColor = null, BackgroundColor = null,
                TextColor = color ?? global::OfficeIMO.OfficeColor.Black, AlternateName = GetNativeControlTitle(sdtRun)
            };
            string prefix = _tableCell ? "WordTable" : "Word";
            if (IsNativeCheckBoxControl(sdtRun)) {
                style.BorderWidth = global::OfficeIMO.OfficeLength.Points(.5D);
                style.BorderColor = global::OfficeIMO.OfficeColor.Black;
                return new PdfCore.PdfInlineFormField(PdfCore.PdfCanvasFormFieldItem.CheckBox(
                    GetNativeCheckBoxFieldName(sdtRun, _fields.Count, prefix + "CheckBox"),
                    IsNativeCheckBoxChecked(sdtRun), "Yes", "Yes", 0D, 0D, fontSize, fontSize, style),
                    checkedAppearanceRun, uncheckedAppearanceRun);
            }
            if (IsNativeDatePickerControl(sdtRun)) {
                return new PdfCore.PdfInlineFormField(PdfCore.PdfCanvasFormFieldItem.Text(
                    GetNativeContentControlFieldName(sdtRun, _fields.Count, prefix + "DatePicker"),
                    GetNativeDatePickerValue(sdtRun), GetNativeContentControlDisplayValue(control),
                    0D, 0D, 1D, fontSize, fontSize, style, style));
            }
            IReadOnlyList<string> options = GetNativeChoiceFieldOptions(sdtRun);
            string value = GetNativeChoiceFieldValue(sdtRun, options) ?? string.Empty;
            bool isComboBox = control.WChild("sdtPr").WChild("dropDownList").IsNone && control.WChild("sdtPr").WChild("comboBox").Exists;
            string kind = isComboBox ? "ComboBox" : "DropDownList";
            // A combo box takes text of its own. Text that is no choice, such as a prompt, selects none.
            style.IsEditableChoice = isComboBox;
            string shown = GetNativeContentControlDisplayValue(control);
            // The text can be the value of an item instead of the name that the item shows.
            if (!options.Contains(shown, StringComparer.Ordinal) && GetNativeChoiceDisplayValue(control, shown) is { } named && options.Contains(named, StringComparer.Ordinal))
                shown = value = named;
            if (!string.Equals(shown, value, StringComparison.Ordinal) && !options.Contains(shown, StringComparer.Ordinal))
                value = isComboBox && control.WChild("sdtPr").WChild("showingPlcHdr").OnOff() != true ? shown : string.Empty;
            return new PdfCore.PdfInlineFormField(PdfCore.PdfCanvasFormFieldItem.Choice(
                GetNativeContentControlFieldName(sdtRun, _fields.Count, prefix + kind), options,
                value.Length == 0 ? Array.Empty<string>() : new[] { value }, 0D, 0D, 1D, fontSize, fontSize, isComboBox: true,
                allowsMultipleSelection: false, style: style));
        }
    }
}
