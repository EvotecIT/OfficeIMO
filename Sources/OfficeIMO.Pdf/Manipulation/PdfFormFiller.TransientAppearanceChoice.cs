using System.Text;

namespace OfficeIMO.Pdf;

internal static partial class PdfFormFiller {
    private static bool TryBuildTransientChoiceAppearance(Dictionary<int, PdfIndirectObject> objects,
        string? defaultAppearance, PdfDictionary?[] fontResources, double width, double height,
        PdfArray options, PdfObject? value, PdfArray? indices, int? topIndex, int flags, PdfFormFieldStyle style,
        out string content, out PdfDictionary? resources, int maximumDecodedBytes,
        int maximumVisibleTextCharacters, CancellationToken cancellationToken) {
        content = string.Empty;
        resources = null;
        ChoiceAppearanceData data = ReadChoiceAppearanceData(objects, options, value, indices, topIndex, flags,
            maximumVisibleTextCharacters, cancellationToken);
        IReadOnlyList<string> labels = data.Labels;
        IReadOnlyList<int> selected = data.Selected;
        double fontSize = ResolveRowFontSize(ReadWidgetAppearanceFontSize(defaultAppearance), height);
        string visibleText = data.VisibleText(height, fontSize, cancellationToken);
        if (!TryPrepareTransientTextFont(objects, defaultAppearance, fontResources, new[] { visibleText }, drawsCells: false, out _,
                out string fontName, out TextAppearanceFontPlan? plan, out resources, maximumDecodedBytes, cancellationToken)) return false;
        content = PdfAcroFormDictionaryBuilder.BuildChoiceListAppearanceContent(width, height, labels.Count, data.GetTopIndex(height, fontSize),
            selected, fontSize, style, (builder, index, baseline, textStyle) => {
                cancellationToken.ThrowIfCancellationRequested();
                builder.Append(PdfAcroFormDictionaryBuilder.BuildTextFieldAppearanceContent(width, height, labels[index],
                    fontSize, textStyle, fontResourceName: fontName, encodeTextSegmentHex: plan?.EncodeTextSegmentHex,
                    measureTextSegmentWidth: plan?.MeasureTextSegmentWidth, singleLineBaseline: baseline));
            });
        return true;
    }
    internal sealed class ChoiceAppearanceData {
        internal IReadOnlyList<string> Labels { get; }
        internal IReadOnlyList<int> Selected { get; }
        private readonly int? _topIndex;
        private readonly int _maximumCharacters;
        internal ChoiceAppearanceData(IReadOnlyList<string> labels, IReadOnlyList<int> selected, int? topIndex, int maximumCharacters) {
            Labels = labels; Selected = selected; _topIndex = topIndex; _maximumCharacters = maximumCharacters;
        }
        /// <summary>The first row shown: the scroll position of the file, or without one the selection when it would be out of sight.</summary>
        internal int GetTopIndex(double height, double fontSize) {
            if (_topIndex.HasValue || Selected.Count == 0) return _topIndex ?? 0;
            int selected = Selected.Min();
            return selected < PdfAcroFormDictionaryBuilder.GetChoiceListCompleteRowCount(height, fontSize) ? 0 : selected;
        }
        internal string VisibleText(double height, double fontSize, CancellationToken cancellationToken) {
            (int first, int visible) = PdfAcroFormDictionaryBuilder.GetChoiceListVisibleRange(height, fontSize, Labels.Count, GetTopIndex(height, fontSize));
            long characters = 0;
            for (int i = first; i < first + visible; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                characters += Labels[i].Length;
                if (characters > _maximumCharacters)
                    throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxDecodedTextCharacters), _maximumCharacters, characters);
            }
            // A row stands on its own: a font with a glyph for "fi" need not have one for "f".
            var text = new StringBuilder((int)Math.Min(int.MaxValue, characters + visible));
            for (int i = first; i < first + visible; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (Labels[i].Length == 0) continue;
                if (text.Length > 0) text.Append('\n');
                text.Append(Labels[i]);
            }
            return text.ToString();
        }
    }

    /// <summary>The rows, selection and scroll position of a list box, or null for other fields. The value is inherited; the selected rows and the scroll position belong to the field itself.</summary>
    internal static ChoiceAppearanceData? ReadChoiceAppearanceData(Dictionary<int, PdfIndirectObject> objects, PdfDictionary field,
        PdfArray? options, int flags, int maximumVisibleTextCharacters, CancellationToken cancellationToken) {
        if ((flags & ComboChoiceFlag) != 0 || options == null) return null;
        PdfObject? value = Read("V", inherited: true);
        int? top = Read("TI", inherited: false) is PdfNumber number && number.Value >= 0 && number.Value <= int.MaxValue ? (int)number.Value : null;
        return ReadChoiceAppearanceData(objects, options, value, Read("I", inherited: false) as PdfArray, top, flags, maximumVisibleTextCharacters, cancellationToken);

        PdfObject? Read(string key, bool inherited) {
            PdfDictionary? current = field;
            var visited = new HashSet<PdfDictionary>();
            while (current != null && visited.Add(current)) {
                if (current.Items.TryGetValue(key, out PdfObject? item)) return ResolveObject(objects, item);
                if (!inherited && current.Items.ContainsKey("T")) return null;
                current = ResolveDictionary(objects, current.Items.TryGetValue("Parent", out PdfObject? parent) ? parent : null);
            }
            return null;
        }
    }

    private static ChoiceAppearanceData ReadChoiceAppearanceData(Dictionary<int, PdfIndirectObject> objects,
        PdfArray options, PdfObject? value, PdfArray? indices, int? topIndex, int flags,
        int maximumVisibleTextCharacters, CancellationToken cancellationToken) {
        var selectedValues = new HashSet<string>(StringComparer.Ordinal);
        if (value is PdfArray values) {
            foreach (PdfObject item in values.Items) {
                cancellationToken.ThrowIfCancellationRequested();
                if (TryReadOptionText(objects, item, out string? text) && text != null) selectedValues.Add(text);
            }
        } else if (value != null && TryReadOptionText(objects, value, out string? single) && single != null) selectedValues.Add(single);
        var selected = new List<int>();
        if (indices != null) foreach (PdfObject item in indices.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (ResolveObject(objects, item) is PdfNumber number && number.Value >= 0 && number.Value < options.Items.Count &&
                number.Value == Math.Truncate(number.Value)) selected.Add((int)number.Value);
        }
        bool useIndices = indices != null;
        var labels = new List<string>(options.Items.Count);
        for (int index = 0; index < options.Items.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfObject? option = ResolveObject(objects, options.Items[index]);
            string export = string.Empty, display = string.Empty;
            if (option is PdfArray pair && pair.Items.Count >= 2) {
                TryReadOptionText(objects, pair.Items[0], out string? exportText);
                TryReadOptionText(objects, pair.Items[1], out string? displayText);
                export = exportText ?? string.Empty; display = displayText ?? string.Empty;
            } else if (option != null && TryReadOptionText(objects, option, out string? label)) export = display = label ?? string.Empty;
            labels.Add(PdfAcroFormDictionaryBuilder.ReplaceLineBreaks(display, " "));
            if (!useIndices && selectedValues.Contains(export) && ((flags & MultiSelectChoiceFlag) != 0 || selected.Count == 0)) selected.Add(index);
        }
        if ((flags & MultiSelectChoiceFlag) == 0 && selected.Count > 1) selected.RemoveRange(1, selected.Count - 1);
        return new ChoiceAppearanceData(labels, selected, topIndex, maximumVisibleTextCharacters);
    }

}
