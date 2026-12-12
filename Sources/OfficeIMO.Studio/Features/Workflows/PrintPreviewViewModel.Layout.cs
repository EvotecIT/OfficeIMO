using CommunityToolkit.Mvvm.ComponentModel;
using OfficeIMO.Workflows;

namespace OfficeIMO.Studio.Features.Workflows;

public sealed record PrintAlignmentChoice(PrintAlignment Value, string Label) {
    public override string ToString() => Label;
}
public sealed record PrintPageSubsetChoice(PrintPageSubset Value, string Label) {
    public override string ToString() => Label;
}
public sealed record PrintColorChoice(PrintColorMode Value, string Label) {
    public override string ToString() => Label;
}

public sealed partial class PrintPreviewViewModel {
    [ObservableProperty] private double _customScalePercent = 100;
    [ObservableProperty] private double _marginLeft = 18;
    [ObservableProperty] private double _marginTop = 18;
    [ObservableProperty] private double _marginRight = 18;
    [ObservableProperty] private double _marginBottom = 18;
    [ObservableProperty] private PrintAlignmentChoice _selectedAlignment = null!;
    [ObservableProperty] private PrintPageSubsetChoice _selectedPageSubset = null!;
    [ObservableProperty] private PrintColorChoice _selectedColor = null!;
    public IReadOnlyList<PrintAlignmentChoice> AlignmentChoices { get; private set; } = [];
    public IReadOnlyList<PrintPageSubsetChoice> PageSubsetChoices { get; private set; } = [];
    public IReadOnlyList<PrintColorChoice> ColorChoices { get; private set; } = [];
    public bool UsesCustomScale => SelectedScale?.Value == PrintScaleMode.Custom;

    private void InitializeLayoutChoices() {
        AlignmentChoices = [
            new(PrintAlignment.TopLeft, T("Alignment.TopLeft")),
            new(PrintAlignment.Top, T("Alignment.Top")),
            new(PrintAlignment.TopRight, T("Alignment.TopRight")),
            new(PrintAlignment.Left, T("Alignment.Left")),
            new(PrintAlignment.Center, T("Alignment.Center")),
            new(PrintAlignment.Right, T("Alignment.Right")),
            new(PrintAlignment.BottomLeft, T("Alignment.BottomLeft")),
            new(PrintAlignment.Bottom, T("Alignment.Bottom")),
            new(PrintAlignment.BottomRight, T("Alignment.BottomRight"))
        ];
        PageSubsetChoices = [
            new(PrintPageSubset.All, T("PageSubset.All")),
            new(PrintPageSubset.Odd, T("PageSubset.Odd")),
            new(PrintPageSubset.Even, T("PageSubset.Even"))
        ];
        ColorChoices = [
            new(PrintColorMode.Color, T("Color.Color")),
            new(PrintColorMode.Grayscale, T("Color.Grayscale"))
        ];
        SelectedAlignment = AlignmentChoices.Single(choice => choice.Value == PrintAlignment.Center);
        SelectedPageSubset = PageSubsetChoices[0];
        SelectedColor = ColorChoices[0];
    }
}
