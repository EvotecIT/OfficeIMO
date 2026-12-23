namespace OfficeIMO.Pdf;

internal sealed partial class PdfAConverter {
    /// <summary>The overprint part of the graphics state, and whether the current colours are ICC-based CMYK.</summary>
    private struct OverprintState {
        private bool _strokeOverprint;
        private bool _fillOverprint;
        private bool _nonzeroMode;
        private bool _strokeIccCmyk;
        private bool _fillIccCmyk;

        internal readonly int Key => (_strokeOverprint ? 1 : 0) | (_fillOverprint ? 2 : 0) | (_nonzeroMode ? 4 : 0) | (_strokeIccCmyk ? 8 : 0) | (_fillIccCmyk ? 16 : 0);

        internal readonly bool OverprintsIccCmyk(bool fill, bool stroke) =>
            _nonzeroMode && (fill && _fillOverprint && _fillIccCmyk || stroke && _strokeOverprint && _strokeIccCmyk);

        internal void SelectColor(bool stroke, bool iccCmyk) {
            if (stroke) _strokeIccCmyk = iccCmyk;
            else _fillIccCmyk = iccCmyk;
        }

        internal void Apply(bool? stroke, bool? fill, double? mode) {
            // OP sets both kinds of overprint unless op is present too.
            if (stroke is bool strokeValue) {
                _strokeOverprint = strokeValue;
                _fillOverprint = strokeValue;
            }
            if (fill is bool fillValue) _fillOverprint = fillValue;
            if (mode is double modeValue) _nonzeroMode = modeValue != 0D;
        }
    }

    private OverprintState _overprint;
    private readonly HashSet<(PdfObject State, PdfObject? Resources)> _selectedStates = new(new ContentKeyComparer());

    private void ApplyOverprint(PdfDictionary state) =>
        _overprint.Apply(ReadBoolean(state, "OP"), ReadBoolean(state, "op"), ReadNumber(state, "OPM"));

    private void CheckOverprint(bool fill, bool stroke, string location, PdfObject owner) {
        if (!_painted || !_overprint.OverprintsIccCmyk(fill, stroke)) return;
        AddViolation(PdfAConversionRefusalReason.ForbiddenGraphicsState, location,
            "The content paints ICC-based CMYK colour with overprint mode 1 and overprinting on, which PDF/A forbids; changing it would change printed output.", owner);
    }

    private bool IsIccCmyk(PdfObject? space) =>
        space is PdfArray { Items.Count: > 1 } array && NameOf(Resolve(array.Items[0])) == "ICCBased" && GetComponentCount(array) == 4;

    private bool? ReadBoolean(PdfDictionary dictionary, string key) =>
        Resolve(dictionary.Items.TryGetValue(key, out PdfObject? value) ? value : null) is PdfBoolean flag ? flag.Value : null;

    private double? ReadNumber(PdfDictionary dictionary, string key) =>
        Resolve(dictionary.Items.TryGetValue(key, out PdfObject? value) ? value : null) is PdfNumber number ? number.Value : null;
}
