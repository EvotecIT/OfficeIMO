namespace OfficeIMO.Pdf;

internal static partial class PdfFormFiller {
    private static bool TryBuildTransientTextAppearance(Dictionary<int, PdfIndirectObject> objects,
        string? defaultAppearance, PdfDictionary?[] fontResources, double width, double height,
        string text, PdfFormFieldStyle style, out string content, out PdfDictionary? resources,
        int maximumDecodedBytes, int maximumMeasurementCharacters, CancellationToken cancellationToken) {
        content = string.Empty;
        string[] candidates = GetDisplayValueCandidates(text, style);
        if (!TryPrepareTransientTextFont(objects, defaultAppearance, fontResources, candidates,
                CreateSplitTextCheck(width, height, ReadWidgetAppearanceFontSize(defaultAppearance), style, maximumMeasurementCharacters, cancellationToken), out string displayValue,
                out string fontName, out TextAppearanceFontPlan? plan, out resources, maximumDecodedBytes, cancellationToken)) return false;
        if (displayValue != candidates[0]) text = displayValue;
        double fontSize = ReadWidgetAppearanceFontSize(defaultAppearance);
        content = PdfAcroFormDictionaryBuilder.BuildTextFieldAppearanceContent(width, height, text, fontSize, style,
            encodedTextHex: plan?.EncodedTextHex, fontResourceName: fontName,
            encodeTextSegmentHex: plan?.EncodeTextSegmentHex, measureTextSegmentWidth: plan?.MeasureTextSegmentWidth,
            maximumMeasurementCharacters: maximumMeasurementCharacters, cancellationToken: cancellationToken);
        return true;
    }

    private static bool TryPrepareTransientTextFont(Dictionary<int, PdfIndirectObject> objects,
        string? defaultAppearance, PdfDictionary?[] fontResources, string[] candidates, Func<TextAppearanceFontPlan, string, bool>? canDraw, out string displayValue,
        out string fontName, out TextAppearanceFontPlan? plan, out PdfDictionary? resources,
        int maximumDecodedBytes, CancellationToken cancellationToken) {
        int unusedObjectNumber = 0;
        bool found = TryCreateFormFontPlan(objects, defaultAppearance, candidates, out displayValue, out plan, addsObjects: false,
            ref unusedObjectNumber, maximumDecodedBytes, compositeOnly: false, canDraw, cancellationToken, fontResources);
        fontName = plan?.FontResourceName ?? "Helv";
        resources = plan?.Resources ?? CreateAppearanceResources();
        return found || PdfWinAnsiEncoding.CanEncodeLayoutText(displayValue);
    }

    private static bool TryResolveTransientRadioSelection(Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary widget, PdfObject? value, out bool selected) {
        string? state = TryReadName(objects, widget, "AS");
        if (state != null) { selected = state != "Off"; return true; }
        string selectedValue = ReadDisplayedFieldText(objects, value);
        selected = false;
        if (selectedValue.Length == 0 || selectedValue == "Off") return true;
        if (TryGetNormalAppearanceObject(objects, widget, out PdfObject? normal) && normal is PdfDictionary states &&
            states.Items.Keys.Any(key => key != "Off")) {
            selected = states.Items.ContainsKey(selectedValue);
            return true;
        }
        PdfDictionary? parent = ResolveDictionary(objects, widget.Items.TryGetValue("Parent", out PdfObject? item) ? item : null);
        if (parent == null || !parent.Items.TryGetValue("Kids", out PdfObject? kidsObject) ||
            ResolveObject(objects, kidsObject) is not PdfArray kids || TryReadChoiceOptions(objects, parent) is not PdfArray options ||
            options.Items.Count != kids.Items.Count) return false;
        for (int index = 0; index < kids.Items.Count; index++) {
            if (!ReferenceEquals(ResolveDictionary(objects, kids.Items[index]), widget)) continue;
            if (!TryReadOptionText(objects, options.Items[index], out string? exportValue)) return false;
            selected = string.Equals(selectedValue, exportValue, StringComparison.Ordinal);
            return true;
        }
        return false;
    }
}
