param(
    [string] $OutputPath = (Join-Path $PSScriptRoot '..\Sources\OfficeIMO.Word\WordOpenXmlValueTypes.Generated.cs')
)

$types = @(
    'WordBibliographySourceType'
    'WordImageBlackWhiteMode'
    'WordImageCompressionQuality'
    'WordChartBarDirection'
    'WordChartBarGrouping'
    'WordTextBoxHorizontalSizeReference'
    'WordBorderStyle'
    'WordCharacterSpacing'
    'WordEndnotePosition'
    'WordFootnotePosition'
    'WordHighlightColor'
    'WordTableHorizontalAlignment'
    'WordTableHorizontalAnchor'
    'WordListLevelAlignment'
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
    'WordTableAlignment'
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
)

& (Join-Path $PSScriptRoot 'Generate-OpenXmlValueTypes.ps1') `
    -Types $types `
    -SharedTypes $sharedTypes `
    -InternalTypes @('WordLineSpacingRule', 'WordThemeColor', 'WordVerticalTextPosition') `
    -Namespace 'OfficeIMO.Word' `
    -ExtensionClassName 'WordOpenXmlValueTypeExtensions' `
    -OutputPath $OutputPath `
    -GeneratorName 'Build/Generate-WordOpenXmlValueTypes.ps1' `
    -EmitTokenParsers `
    -MarkupKind 'wordprocessing'
