param(
    [string] $OutputPath = (Join-Path $PSScriptRoot '..\OfficeIMO.Word\WordOpenXmlValueTypes.Generated.cs'),
    [string] $SdkOutputPath = (Join-Path (Split-Path -Parent ([IO.Path]::GetFullPath($OutputPath))) 'OpenXmlSdk/WordValueTypes.OpenXmlSdkBridge.Generated.cs')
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

# Engine bridges still convert these to and from SDK values; drop entries as the bridge code goes.
$sdkTypeNames = [ordered]@{
    'WordImageBlackWhiteMode' = 'DocumentFormat.OpenXml.Drawing.BlackWhiteModeValues'
    'WordImageCompressionQuality' = 'DocumentFormat.OpenXml.Drawing.BlipCompressionValues'
    'WordChartBarDirection' = 'DocumentFormat.OpenXml.Drawing.Charts.BarDirectionValues'
    'WordChartBarGrouping' = 'DocumentFormat.OpenXml.Drawing.Charts.BarGroupingValues'
    'WordTextBoxHorizontalSizeReference' = 'DocumentFormat.OpenXml.Office2010.Word.Drawing.SizeRelativeHorizontallyValues'
    'WordBorderStyle' = 'DocumentFormat.OpenXml.Wordprocessing.BorderValues'
    'WordEndnotePosition' = 'DocumentFormat.OpenXml.Wordprocessing.EndnotePositionValues'
    'WordFootnotePosition' = 'DocumentFormat.OpenXml.Wordprocessing.FootnotePositionValues'
    'WordHighlightColor' = 'DocumentFormat.OpenXml.Wordprocessing.HighlightColorValues'
    'WordTableHorizontalAlignment' = 'DocumentFormat.OpenXml.Wordprocessing.HorizontalAlignmentValues'
    'WordTableHorizontalAnchor' = 'DocumentFormat.OpenXml.Wordprocessing.HorizontalAnchorValues'
    'WordListLevelAlignment' = 'DocumentFormat.OpenXml.Wordprocessing.LevelJustificationValues'
    'WordListLevelSuffix' = 'DocumentFormat.OpenXml.Wordprocessing.LevelSuffixValues'
    'WordLineSpacingRule' = 'DocumentFormat.OpenXml.Wordprocessing.LineSpacingRuleValues'
    'WordCellMerge' = 'DocumentFormat.OpenXml.Wordprocessing.MergedCellValues'
    'WordNumberFormat' = 'DocumentFormat.OpenXml.Wordprocessing.NumberFormatValues'
    'WordNoteNumberRestart' = 'DocumentFormat.OpenXml.Wordprocessing.RestartNumberValues'
    'WordShadingPattern' = 'DocumentFormat.OpenXml.Wordprocessing.ShadingPatternValues'
    'WordTabLeader' = 'DocumentFormat.OpenXml.Wordprocessing.TabStopLeaderCharValues'
    'WordTabAlignment' = 'DocumentFormat.OpenXml.Wordprocessing.TabStopValues'
    'WordTableOverlap' = 'DocumentFormat.OpenXml.Wordprocessing.TableOverlapValues'
    'WordTableAlignment' = 'DocumentFormat.OpenXml.Wordprocessing.TableRowAlignmentValues'
    'WordTableWidthUnit' = 'DocumentFormat.OpenXml.Wordprocessing.TableWidthUnitValues'
    'WordThemeColor' = 'DocumentFormat.OpenXml.Wordprocessing.ThemeColorValues'
    'WordTableVerticalPositionAlignment' = 'DocumentFormat.OpenXml.Wordprocessing.VerticalAlignmentValues'
    'WordTableVerticalAnchor' = 'DocumentFormat.OpenXml.Wordprocessing.VerticalAnchorValues'
    'WordVerticalTextPosition' = 'DocumentFormat.OpenXml.Wordprocessing.VerticalPositionValues'
    'WordVerticalCharacterAlignment' = 'DocumentFormat.OpenXml.Wordprocessing.VerticalTextAlignmentValues'
    'OfficeChartLegendPosition' = 'DocumentFormat.OpenXml.Drawing.Charts.LegendPositionValues'
    'OfficePresetShapeType' = 'DocumentFormat.OpenXml.Drawing.ShapeTypeValues'
    'OfficePageOrientation' = 'DocumentFormat.OpenXml.Wordprocessing.PageOrientationValues'
}

& (Join-Path $PSScriptRoot 'Generate-OpenXmlValueTypes.ps1') `
    -Types $types `
    -SharedTypes $sharedTypes `
    -Namespace 'OfficeIMO.Word' `
    -ExtensionClassName 'WordOpenXmlValueTypeExtensions' `
    -OutputPath $OutputPath `
    -SdkTypeNames $sdkTypeNames `
    -GeneratorName 'Build/Generate-WordOpenXmlValueTypes.ps1' `
    -TokenOnlyTypes @("WordBibliographySourceType", "WordCharacterSpacing", "WordZoomPreset") `
    -EmitTokenParsers `
    -SdkOutputPath $SdkOutputPath `
    -MarkupKind 'wordprocessing'
