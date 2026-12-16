using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO.Visio;
using PSWriteOffice.Cmdlets.Imaging;

namespace PSWriteOffice.Cmdlets.Visio;

/// <summary>Creates discoverable page and rendering settings for Export-OfficeDocumentImage when it renders Visio diagrams.</summary>
/// <example><summary>Render a Visio page with a supplied font and no connector labels.</summary>
/// <code>$options = New-OfficeVisioImageExportOptions -FontPath ./Fonts/Inter.ttf -Font Inter -Content ShapeText, StencilArtwork
/// Export-OfficeDocumentImage -Path ./Diagram.vsdx -Page 1 -Format Svg -OutputDirectory ./Preview -Options $options</code></example>
/// <example>
///   <summary>Render diagrams for documentation.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$image = New-OfficeVisioImageExportOptions -FontPath .\Fonts\Inter.ttf -Supersampling 2
/// Get-ChildItem -Path .\Diagrams -Filter *.vsdx | Export-OfficeDocumentImage -OutputDirectory .\Docs\images -Format Png -BackgroundColor White -Dpi 192 -Options $image</code>
///   <para>Uses the documentation font, supersampling for smooth lines and a white background.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeVisioImageExportOptions", DefaultParameterSetName = "Options")]
[OutputType(typeof(VisioImageExportOptions))]
public sealed class NewOfficeVisioImageExportOptionsCommand : OfficeImageOptionsCommandBase<VisioImageExportOptions> {
    /// <summary>Diagram parts to draw: ShapeText, ConnectorLabels and StencilArtwork. Defaults to All.</summary>
    [Parameter(ParameterSetName = "Options")] public VisioImageContent Content { get; set; }
    /// <summary>Resolve connector-label overlaps.</summary>
    [Parameter] public SwitchParameter NoConnectorLabelOverlapResolution { get; set; }
    /// <summary>Raster supersampling factor.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? Supersampling { get; set; }
    /// <summary>Include an XML declaration in SVG output.</summary>
    [Parameter] public SwitchParameter IncludeSvgXmlDeclaration { get; set; }

    /// <summary>Literal TrueType or OpenType font file used for text the diagram's own fonts do not cover.</summary>
    [Parameter] public string? FontPath { get; set; }
    /// <summary>Family name for the FontPath face; shapes that name this family use it directly. Defaults to the file name.</summary>
    [Parameter] public string? Font { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new VisioImageExportOptions();
        ApplyCommon(options);
        if (IsBound(nameof(Content))) options.Content = Content;
        Apply(nameof(NoConnectorLabelOverlapResolution), value => options.ResolveConnectorLabelOverlaps = !value);
        if (Supersampling.HasValue) options.Supersampling = Supersampling.Value;
        Apply(nameof(IncludeSvgXmlDeclaration), value => options.IncludeSvgXmlDeclaration = value);
        if (Font != null && FontPath == null) throw new PSArgumentException("Font names the face loaded from FontPath; supply FontPath.");
        if (FontPath != null) {
            string path = OfficePath.ResolveInput(SessionState, FontPath, literal: true)[0];
            string family = string.IsNullOrWhiteSpace(Font) ? System.IO.Path.GetFileNameWithoutExtension(path) : Font!.Trim();
            if (!options.Fonts.TryAdd(family, System.IO.File.ReadAllBytes(path)))
                throw new PSArgumentException("FontPath must be a TrueType or OpenType font file.");
            options.Fonts.AddFallbackFamily(family);
        }
        WriteObject(options);
    }
    private void Apply(string name, System.Action<bool> setter) { if (IsBound(name)) setter(((SwitchParameter)MyInvocation.BoundParameters[name]).IsPresent); }
}
