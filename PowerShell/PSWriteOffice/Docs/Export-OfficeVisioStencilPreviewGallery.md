---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Export-OfficeVisioStencilPreviewGallery
## SYNOPSIS
Exports preview artwork from a Visio stencil package into a browsable HTML gallery.

## SYNTAX
### Path (Default)
```powershell
Export-OfficeVisioStencilPreviewGallery [-Path] <string> [-OutputDirectory] <string> [-Title <string>] [-MasterName <string[]>] [-IncludeUnsupportedMasters] [-NoLearnMasterDimensions] [-PreviewDirectoryName <string>] [-IndexFileName <string>] [-NoIndex] [-NoThumbnails] [-ThumbnailDirectoryName <string>] [-ThumbnailWidth <int>] [-ThumbnailHeight <int>] [-DefaultWidth <OfficeLength>] [-DefaultHeight <OfficeLength>] [-NoClobber] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Export-OfficeVisioStencilPreviewGallery [-OutputDirectory] <string> -LiteralPath <string> [-Title <string>] [-MasterName <string[]>] [-IncludeUnsupportedMasters] [-NoLearnMasterDimensions] [-PreviewDirectoryName <string>] [-IndexFileName <string>] [-NoIndex] [-NoThumbnails] [-ThumbnailDirectoryName <string>] [-ThumbnailWidth <int>] [-ThumbnailHeight <int>] [-DefaultWidth <OfficeLength>] [-DefaultHeight <OfficeLength>] [-NoClobber] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Exports preview artwork from a Visio stencil package into a browsable HTML gallery.

## EXAMPLES

### EXAMPLE 1
```powershell
$gallery = Export-OfficeVisioStencilPreviewGallery -Path .\MyShapes.vssx -OutputDirectory .\StencilGallery -Title 'Custom stencil previews' -PassThru
$gallery | Select-Object PackagePath, IndexPath, BrowserRenderableCount, ThumbnailCount
```

Extracts preview artwork from package-backed masters and writes preview files plus an HTML index.

### EXAMPLE 2
```powershell
Get-ChildItem -Path .\Stencils -Filter *.vssx | ForEach-Object {
                $gallery = @{
                    LiteralPath = $_.FullName
                    OutputDirectory = Join-Path .\StencilPreview $_.BaseName
                    Title = "$($_.BaseName) stencils"
                    ThumbnailWidth = 240
                    ThumbnailHeight = 180
                }
                Export-OfficeVisioStencilPreviewGallery @gallery -PassThru
            }
```

Builds one titled gallery per package with larger thumbnails for the design team.

## PARAMETERS

### -DefaultHeight
Default height for package-backed stencils when dimensions cannot be learned.

```yaml
Type: OfficeLength
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -DefaultWidth
Default width for package-backed stencils when dimensions cannot be learned.

```yaml
Type: OfficeLength
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeUnsupportedMasters
Include unsupported package masters when looking for preview artwork.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IndexFileName
Generated HTML index file name.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal Visio package path.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: FullName, PSPath
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -MasterName
Optional master filters for package-backed catalogs.

```yaml
Type: String[]
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoClobber
Refuse to write into a folder that already holds a gallery index or preview folder. Without it the gallery files are replaced.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoIndex
Do not write an HTML index file.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoLearnMasterDimensions
Skip reading master dimensions from package master parts.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoThumbnails
Do not write browser-renderable thumbnail wrappers.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputDirectory
Directory that receives preview payloads, thumbnails, and the HTML index.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit the structured gallery result after the files are written.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Visio package path, such as .vsdx, .vssx, or .vstx.

```yaml
Type: String
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PreviewDirectoryName
Subdirectory that receives extracted preview payload files.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ThumbnailDirectoryName
Subdirectory that receives generated thumbnail wrappers.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ThumbnailHeight
Generated thumbnail height in pixels.

```yaml
Type: Int32
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ThumbnailWidth
Generated thumbnail width in pixels.

```yaml
Type: Int32
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Title
Gallery title. When omitted, a title is derived from the package name.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String`

## OUTPUTS

- `OfficeIMO.Visio.Stencils.VisioStencilPreviewGallery`

## RELATED LINKS

- None
