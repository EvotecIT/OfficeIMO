namespace OfficeIMO.Pdf;

/// <summary>Keeps the PDF natural height independent of the order in which the style is configured.</summary>
internal struct PdfStyleLineSpacing {
    private double? _naturalMultiplier;
    private PdfLineSpacing? _layout;

    internal OfficeLineSpacing? Value {
        get => _layout?.Value;
        set => _layout = value is OfficeLineSpacing spacing ? new PdfLineSpacing(spacing, NaturalMultiplier) : null;
    }

    internal double NaturalMultiplier {
        get => _naturalMultiplier ?? PdfLineSpacing.DefaultNaturalMultiplier;
        set {
            PdfLineSpacing.ValidateNaturalMultiplier(value);
            _naturalMultiplier = value;
            if (_layout?.Rule == OfficeLineSpacingRule.AtLeast) _layout = _layout.WithNaturalMultiplier(value);
        }
    }

    internal void Inherit(PdfStyleLineSpacing defaults) {
        _layout ??= defaults._layout;
        _naturalMultiplier ??= defaults._naturalMultiplier;
        if (_layout?.Rule == OfficeLineSpacingRule.AtLeast && _layout.NaturalMultiplier != NaturalMultiplier)
            _layout = _layout.WithNaturalMultiplier(NaturalMultiplier);
    }

    // Converters can supply baseline, grid and font metrics that the public spacing value cannot carry.
    internal PdfLineSpacing? Layout {
        get => _layout;
        set {
            _layout = value;
            if (value?.Rule == OfficeLineSpacingRule.AtLeast) _naturalMultiplier = value.NaturalMultiplier;
        }
    }
}
