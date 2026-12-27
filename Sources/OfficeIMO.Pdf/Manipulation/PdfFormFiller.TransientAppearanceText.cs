namespace OfficeIMO.Pdf;

internal static partial class PdfFormFiller {
    private static bool TryBuildTransientTextAppearance(Dictionary<int, PdfIndirectObject> objects,
        string? defaultAppearance, PdfDictionary? defaultResources, double width, double height,
        string text, PdfFormFieldStyle style, out string content, out PdfDictionary? resources,
        int maximumDecodedBytes, int maximumMeasurementCharacters, CancellationToken cancellationToken) {
        content = string.Empty;
        resources = null;
        string fontName = string.Empty;
        TextAppearanceFontPlan? plan = null;
        bool prepared = false;
        foreach (string candidate in GetDisplayValueCandidates(text, style)) {
            if (!TryPrepareTransientTextFont(objects, defaultAppearance, defaultResources, candidate, out string candidateFont,
                    out TextAppearanceFontPlan? candidatePlan, out PdfDictionary? candidateResources, maximumDecodedBytes, cancellationToken) ||
                prepared && candidatePlan == null) continue;
            (prepared, fontName, plan, resources) = (true, candidateFont, candidatePlan, candidateResources);
            if (!style.IsPassword) text = candidate;
            if (plan != null) break;
        }
        if (!prepared) return false;
        double fontSize = ReadWidgetAppearanceFontSize(defaultAppearance);
        content = PdfAcroFormDictionaryBuilder.BuildTextFieldAppearanceContent(width, height, text, fontSize, style,
            encodedTextHex: plan?.EncodedTextHex, fontResourceName: fontName,
            encodeTextSegmentHex: plan?.EncodeTextSegmentHex, measureTextSegmentWidth: plan?.MeasureTextSegmentWidth,
            maximumMeasurementCharacters: maximumMeasurementCharacters, cancellationToken: cancellationToken);
        return true;
    }

    private static bool TryPrepareTransientTextFont(Dictionary<int, PdfIndirectObject> objects,
        string? defaultAppearance, PdfDictionary? defaultResources, string displayedText,
        out string fontName, out TextAppearanceFontPlan? plan, out PdfDictionary? resources,
        int maximumDecodedBytes, CancellationToken cancellationToken) {
        resources = null;
        fontName = "Helv";
        plan = null;
        if (PdfDefaultAppearanceParser.TryReadFontResourceName(defaultAppearance, out string selectedName) &&
            defaultResources != null && ResolveDictionary(objects,
                defaultResources.Items.TryGetValue("Font", out PdfObject? fontsObject) ? fontsObject : null) is PdfDictionary fonts &&
            fonts.Items.TryGetValue(selectedName, out PdfObject? fontObject) && ResolveDictionary(objects, fontObject) is PdfDictionary font) {
            if (font.Get<PdfName>("Subtype")?.Name == "Type0") {
                if (!TryCreateInheritedTextAppearanceFontPlan(objects, selectedName, fontObject, displayedText, out plan,
                        maximumDecodedBytes, cancellationToken)) return false;
                resources = plan!.Resources;
                fontName = selectedName;
            }
        }
        int unusedObjectNumber = 0;
        if (plan == null && TryCreateSelectedFontPlan(objects, defaultAppearance, displayedText, out plan, addsObjects: false, ref unusedObjectNumber, maximumDecodedBytes, compositeOnly: false, cancellationToken, defaultResources)) {
            resources = plan!.Resources;
            fontName = plan.FontResourceName;
        }
        if (plan == null && TryCreateInheritedTextAppearanceFontPlan(objects, defaultResources, displayedText, out plan, maximumDecodedBytes, cancellationToken)) {
            resources = plan!.Resources;
            fontName = plan.FontResourceName;
        }
        if (plan == null && !PdfWinAnsiEncoding.CanEncodeLayoutText(displayedText)) return false;
        resources ??= CreateAppearanceResources();
        return true;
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
