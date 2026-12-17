param(
    [string] $OutputPath = (Join-Path $PSScriptRoot '..\Sources\OfficeIMO.Word\WordOpenXmlValueTypes.Generated.cs')
)

$types = @(
    'WordBibliographySourceType'
    'WordImageBlackWhiteMode'
    'WordImageCompressionQuality'
    'WordTextBoxHorizontalSizeReference'
    'WordBorderStyle'
    'WordCharacterSpacing'
    'WordEndnotePosition'
    'WordFootnotePosition'
    'WordHighlightColor'
    'WordHorizontalPlacement'
    'WordTableHorizontalAnchor'
    'WordListLevelSuffix'
    'WordLineSpacingRule'
    'WordCellMerge'
    'WordNumberFormat'
    'WordZoomPreset'
    'WordNoteNumberRestart'
    'WordShadingPattern'
    'WordTabLeader'
    'WordTabAlignment'
    'WordTableOverlap'
    'WordTableWidthUnit'
    'WordThemeColor'
    'WordTableVerticalPositionAlignment'
    'WordTableVerticalAnchor'
    'WordVerticalTextPosition'
    'WordVerticalCharacterAlignment'
)

$sharedTypes = @(
    'OfficeChartLegendPosition'
    'OfficePresetShapeType'
    'OfficePageOrientation'
    'OfficeHorizontalAlignment'
)

& (Join-Path $PSScriptRoot 'Generate-OpenXmlValueTypes.ps1') `
    -Types $types `
    -SharedTypes $sharedTypes `
    -InternalTypes @('WordTableWidthUnit', 'WordLineSpacingRule', 'WordThemeColor', 'WordVerticalTextPosition') `
    -Namespace 'OfficeIMO.Word' `
    -ExtensionClassName 'WordOpenXmlValueTypeExtensions' `
    -OutputPath $OutputPath `
    -GeneratorName 'Build/Generate-WordOpenXmlValueTypes.ps1' `
    -EmitTokenParsers `
    -MarkupKind 'wordprocessing'
