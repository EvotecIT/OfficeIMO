using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Visio;

namespace PSWriteOffice.Cmdlets.Visio;

/// <summary>Shared placement and drawing parameters for the Visio shape commands.</summary>
public abstract class OfficeVisioShapeCmdlet : OfficeVisioTextCmdlet {
    /// <summary>Target page; the current page is used inside a Visio content block.</summary>
    [Parameter(ValueFromPipeline = true)]
    public VisioPage? Page { get; set; }

    /// <summary>Key used by connector and layout commands within the block.</summary>
    [Parameter]
    public string? Key { get; set; }

    /// <summary>Distance from the page's left edge to the shape's left edge. A number means points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength Left { get; set; } = OfficeLength.Inches(1);

    /// <summary>Distance from the page's top edge to the shape's top edge. A number means points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength Top { get; set; } = OfficeLength.Inches(1);

    /// <summary>Shape width. A number means points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Width { get; set; }

    /// <summary>Shape height. A number means points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Height { get; set; }

    /// <summary>Optional shape name; otherwise Key is used.</summary>
    [Parameter]
    public string? Name { get; set; }

    /// <summary>Optional universal shape name.</summary>
    [Parameter]
    public string? NameU { get; set; }

    /// <summary>Fill color or semantic role resolved through the default Office theme.</summary>
    [Parameter, OfficeColorTransformation, ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? FillColor { get; set; }

    /// <summary>Native fill pattern: 0 has no fill, 1 is solid, and 2 through 40 select built-in patterns.</summary>
    [Parameter, ValidateRange(0, 40)]
    public int? FillPattern { get; set; }

    /// <summary>Outline color or semantic role resolved through the default Office theme.</summary>
    [Parameter, OfficeColorTransformation, ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? StrokeColor { get; set; }

    /// <summary>Outline width. A number means points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? StrokeWidth { get; set; }

    /// <summary>Outline dash style.</summary>
    [Parameter]
    public OfficeStrokeDashStyle? StrokeDashStyle { get; set; }

    /// <summary>Clockwise rotation in degrees.</summary>
    [Parameter]
    public double? Rotation { get; set; }

    /// <summary>Width used when -Width is omitted.</summary>
    protected virtual OfficeLength DefaultWidth => OfficeLength.Inches(2);

    /// <summary>Height used when -Height is omitted.</summary>
    protected virtual OfficeLength DefaultHeight => OfficeLength.Inches(1);

    /// <summary>Creates the native shape at the bound placement.</summary>
    private protected abstract VisioShape CreateShape(VisioPage page, VisioDslContext? context);

    /// <inheritdoc />
    protected override void ProcessRecord() {
        VisioDslContext? context = VisioDslContext.Current;
        VisioPage page = Page ?? VisioDslContext.Require(this).RequirePage();
        VisioShape shape = CreateShape(page, context);
        if (!string.IsNullOrWhiteSpace(Name ?? Key)) shape.Name = Name ?? Key;
        if (!string.IsNullOrWhiteSpace(NameU)) shape.NameU = NameU;
        if (FillColor.HasValue) shape.FillColor = FillColor.Value.Resolve(OfficeTheme.Default);
        if (FillPattern.HasValue) shape.FillPattern = FillPattern.Value;
        if (StrokeColor.HasValue) shape.StrokeColor = StrokeColor.Value.Resolve(OfficeTheme.Default);
        if (StrokeWidth.HasValue) shape.StrokeWidth = StrokeWidth.Value;
        if (StrokeDashStyle.HasValue) shape.StrokeDashStyle = StrokeDashStyle.Value;
        if (Rotation.HasValue) shape.Rotation = Rotation.Value;
        ApplyTextStyle(shape);
        context?.RegisterShape(page, Key, shape);
        WritePassThru(shape);
    }
}
