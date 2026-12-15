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
///     Set-OfficeWordImage -Width 320 -Wrap Square -Title 'Report image' -Description 'Image used in the report'
/// $doc | Save-OfficeWord -Path .\Report-Images.docx</code>
///   <para>Gets OfficeIMO image objects from an open document, applies thin image metadata and layout updates, and saves the document.</para>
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

    /// <summary>Top crop value.</summary>
    [Parameter] public int? CropTop { get; set; }

    /// <summary>Bottom crop value.</summary>
    [Parameter] public int? CropBottom { get; set; }

    /// <summary>Left crop value.</summary>
    [Parameter] public int? CropLeft { get; set; }

    /// <summary>Right crop value.</summary>
    [Parameter] public int? CropRight { get; set; }

    /// <summary>Image rotation in degrees.</summary>
    [Parameter] public int? Rotation { get; set; }

    /// <summary>Fixed opacity from 0 (transparent) to 1 (opaque), kept to a whole percent.</summary>
    [Parameter, ValidateRange(0D, 1D)] public double? Opacity { get; set; }

    /// <summary>Horizontally flip the image.</summary>
    [Parameter] public SwitchParameter HorizontalFlip { get; set; }

    /// <summary>Vertically flip the image.</summary>
    [Parameter] public SwitchParameter VerticalFlip { get; set; }

    /// <summary>Image title metadata.</summary>
    [Parameter] public string? Title { get; set; }

    /// <summary>Image alternate text metadata.</summary>
    [Parameter] public string? Description { get; set; }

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
        if (MyInvocation.BoundParameters.ContainsKey(nameof(CropTop))) Image.CropTopRatio = ((double?)(CropTop)) / 100000D;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(CropBottom))) Image.CropBottomRatio = ((double?)(CropBottom)) / 100000D;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(CropLeft))) Image.CropLeftRatio = ((double?)(CropLeft)) / 100000D;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(CropRight))) Image.CropRightRatio = ((double?)(CropRight)) / 100000D;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Rotation))) Image.Rotation = Rotation;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Opacity))) Image.FixedOpacity = Opacity.HasValue ? (int)Math.Round(Opacity.Value * 100D, MidpointRounding.AwayFromZero) : null;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(HorizontalFlip))) Image.HorizontalFlip = HorizontalFlip.IsPresent;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(VerticalFlip))) Image.VerticalFlip = VerticalFlip.IsPresent;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Title))) Image.AltTextTitle = Title;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Description))) Image.AltText = Description;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Hidden))) Image.Hidden = Hidden.IsPresent;

        if (PassThru.IsPresent)
        {
            WriteObject(Image);
        }
    }
}
