using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Word;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Updates OfficeIMO Word image sizing, wrapping, crop, and metadata.</summary>
/// <example>
///   <summary>Resize and describe all report images.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$doc = Open-OfficeWord -Path .\Report.docx
/// $doc |
///     Get-OfficeWordImage |
///     Set-OfficeWordImage -Width 320 -Wrap Square -Title 'Report image' -AltText 'Image used in the report'
/// $doc | Save-OfficeWord -Path .\Report-Images.docx</code>
///   <para>Gets OfficeIMO image objects from an open document, applies thin image metadata and layout updates, and saves the document.</para>
/// </example>
/// <example>
///   <summary>Fix missing alternative text.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$doc = Open-OfficeWord -Path .\Guides\New-Laptop-Setup.docx
/// Get-OfficeWordImage -Document $doc |
///     Where-Object { -not $_.AltText } |
///     Set-OfficeWordImage -Width 14cm -AltText 'Screenshot of the setup step'
/// Save-OfficeWord -Document $doc
/// Close-OfficeWord -Document $doc</code>
///   <para>Gives every image without a description a placeholder text and a consistent width for accessibility review.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeWordImage", DefaultParameterSetName = "Default")]
[OutputType(typeof(WordImage))]
public sealed class SetOfficeWordImageCommand : PSCmdlet
{
    /// <summary>Image to update.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = "Default")]
    public WordImage Image { get; set; } = null!;

    /// <summary>Image width; numbers mean points and unit suffixes are accepted.</summary>
    [Parameter, OfficeLengthTransformation] public OfficeLength? Width { get; set; }

    /// <summary>Image height; numbers mean points and unit suffixes are accepted.</summary>
    [Parameter, OfficeLengthTransformation] public OfficeLength? Height { get; set; }

    /// <summary>Text wrapping mode.</summary>
    [Parameter] public WordTextWrapping? Wrap { get; set; }

    /// <summary>Fraction of the source image cut from the top edge, from 0 to 1; the displayed frame keeps its size.</summary>
    [Parameter, ValidateRange(0D, 1D)] public double? CropTop { get; set; }

    /// <summary>Fraction of the source image cut from the bottom edge, from 0 to 1; the displayed frame keeps its size.</summary>
    [Parameter, ValidateRange(0D, 1D)] public double? CropBottom { get; set; }

    /// <summary>Fraction of the source image cut from the left edge, from 0 to 1; the displayed frame keeps its size.</summary>
    [Parameter, ValidateRange(0D, 1D)] public double? CropLeft { get; set; }

    /// <summary>Fraction of the source image cut from the right edge, from 0 to 1; the displayed frame keeps its size.</summary>
    [Parameter, ValidateRange(0D, 1D)] public double? CropRight { get; set; }

    /// <summary>Image rotation in degrees.</summary>
    [Parameter] public int? Rotation { get; set; }

    /// <summary>Opacity from 0 (transparent) to 1 (opaque).</summary>
    [Parameter, ValidateRange(0D, 1D)] public double? Opacity { get; set; }

    /// <summary>Horizontally flip the image.</summary>
    [Parameter] public SwitchParameter HorizontalFlip { get; set; }

    /// <summary>Vertically flip the image.</summary>
    [Parameter] public SwitchParameter VerticalFlip { get; set; }

    /// <summary>Image title metadata.</summary>
    [Parameter] public string? Title { get; set; }

    /// <summary>Image alternate text metadata.</summary>
    [Parameter] public string? AltText { get; set; }

    /// <summary>Whether the image is hidden.</summary>
    [Parameter] public SwitchParameter Hidden { get; set; }

    /// <summary>Emit the updated image.</summary>
    [Parameter] public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        if (Image == null)
        {
            return;
        }

        if (Width.HasValue && Width.Value <= OfficeLength.Zero) throw new PSArgumentOutOfRangeException(nameof(Width));
        if (Height.HasValue && Height.Value <= OfficeLength.Zero) throw new PSArgumentOutOfRangeException(nameof(Height));

        if (MyInvocation.BoundParameters.ContainsKey(nameof(Width))) Image.Width = Width;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Height))) Image.Height = Height;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Wrap))) Image.WrapText = Wrap;
        if (CropTop.HasValue || CropBottom.HasValue || CropLeft.HasValue || CropRight.HasValue) {
            OfficeImageSourceCrop crop = Image.Crop;
            Image.Crop = OfficeImageSourceCrop.FromStrictFractions(CropLeft ?? crop.Left, CropTop ?? crop.Top, CropRight ?? crop.Right, CropBottom ?? crop.Bottom);
        }
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Rotation))) Image.Rotation = Rotation;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Opacity))) Image.Opacity = Opacity;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(HorizontalFlip))) Image.HorizontalFlip = HorizontalFlip.IsPresent;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(VerticalFlip))) Image.VerticalFlip = VerticalFlip.IsPresent;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Title))) Image.AltTextTitle = Title;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(AltText))) Image.AltText = AltText;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Hidden))) Image.Hidden = Hidden.IsPresent;

        if (PassThru.IsPresent)
        {
            WriteObject(Image);
        }
    }
}
