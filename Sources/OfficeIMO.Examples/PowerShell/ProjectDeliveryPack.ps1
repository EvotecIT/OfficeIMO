<#
.SYNOPSIS
Creates an editable milestone register and a dated delivery review from one CSV.
.DESCRIPTION
Status follows progress and due date: completed milestones are Done; incomplete milestones
before the snapshot date are Overdue. Workbook status formulas recalculate after edits.
Word and PDF are dated snapshots; regenerate them after changing the input.
.EXAMPLE
./ProjectDeliveryPack.ps1 -InputPath ./ProjectMilestones.csv -OutputDirectory ./out
.EXAMPLE
./ProjectDeliveryPack.ps1 -InputPath ./Milestones.csv -AsOfDate 2026-10-02 -OutputDirectory ./out
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [string] $InputPath = '',
    [datetime] $AsOfDate = '2026-09-30',
    [string] $ModuleVersion
)

$ErrorActionPreference = 'Stop'
$usingSampleInput = -not $InputPath
if (-not $InputPath) { $InputPath = Join-Path $PSScriptRoot 'Data/ProjectMilestones.csv' }
$reviewContext = if ($usingSampleInput) { 'Service rollout' } else { 'Milestone snapshot' }
$sampleNotice = if ($usingSampleInput) { 'Synthetic sample. ' } else { '' }
if ($ModuleVersion) {
    Import-Module PSWriteOffice -RequiredVersion $ModuleVersion -ErrorAction Stop
} else {
    Import-Module PSWriteOffice -ErrorAction Stop
}
$culture = [Globalization.CultureInfo]::InvariantCulture
$snapshotDate = $AsOfDate.Date
$inputRows = @(Import-Csv -LiteralPath $InputPath -Encoding UTF8)
if (-not $inputRows.Count) { throw 'Provide at least one milestone in the project CSV.' }
$rows = @(foreach ($item in $inputRows) {
    foreach ($field in 'Milestone','Owner','DueDate','Progress','NextAction') {
        if ($field -notin $item.PSObject.Properties.Name -or [string]::IsNullOrWhiteSpace($item.$field)) {
            throw "Every milestone needs a value for $field."
        }
    }
    $due = [datetime]::ParseExact($item.DueDate, 'yyyy-MM-dd', $culture)
    $progress = [int]::Parse($item.Progress, $culture)
    if ($progress -lt 0 -or $progress -gt 100) { throw "Progress must be an integer from 0 to 100 for $($item.Milestone)." }
    $status = if ($progress -eq 100) { 'Done' } elseif ($due -lt $snapshotDate) { 'Overdue' } else { 'On track' }
    [pscustomobject]@{ Milestone=$item.Milestone; Owner=$item.Owner; DueDate=$due;
        Progress=$progress; Status=$status; NextAction=$item.NextAction }
})
$overdue = @($rows | Where-Object Status -eq 'Overdue' | Sort-Object DueDate)
$done = @($rows | Where-Object Status -eq 'Done')
$lastRow = $rows.Count + 1
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
$xlsx = Join-Path $OutputDirectory 'ProjectDeliveryPack.xlsx'
$docx = Join-Path $OutputDirectory 'ProjectDeliveryPack.docx'
$pdf = Join-Path $OutputDirectory 'ProjectDeliveryPack.pdf'

#region Excerpt:pswriteoffice-project-delivery
New-OfficeExcel -Path $xlsx -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Review' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelColumn -Column A -Width 44
        Set-OfficeExcelColumn -Column B -Width 24
        Set-OfficeExcelCell -Address A1 -Value "$reviewContext | delivery review"
        Set-OfficeExcelRow -Row 1 -Bold $true -Height 32
        Set-OfficeExcelCell -Address A2 -Value 'Snapshot date'
        Set-OfficeExcelCell -Address B2 -Value $snapshotDate.ToOADate() -NumberFormat 'yyyy-mm-dd'
        Set-OfficeExcelCell -Address A3 -Value 'Completed milestones'
        Set-OfficeExcelCell -Address B3 -Formula "COUNTIF(Milestones!E2:E$lastRow,`"Done`")"
        Set-OfficeExcelCell -Address A4 -Value 'Overdue milestones'
        Set-OfficeExcelCell -Address B4 -Formula "COUNTIF(Milestones!E2:E$lastRow,`"Overdue`")"
        Set-OfficeExcelCell -Address A6 -Value 'Update the snapshot date, due dates and progress to review another scenario.'
        Set-OfficeExcelRow -Row 6 -WrapText $true -Height 42
        Set-OfficeExcelCell -Address A7 -Value 'Regenerate the Word/PDF review from the revised CSV for distribution.'
        Set-OfficeExcelRow -Row 7 -WrapText $true -Height 34
        Set-OfficeExcelPageSetup -FitToWidth 1 -FitToHeight 0 -PrintArea 'A1:B7'
    }
    ExcelSheet 'Milestones' {
        ExcelTable -InputObject $rows -Name 'DeliveryMilestones' -Style TableStyleMedium4
        Set-OfficeExcelSheetView -FreezeRows 1
        Set-OfficeExcelColumn -Column A -Width 36
        Set-OfficeExcelColumn -Column B -Width 24
        Set-OfficeExcelColumn -Column C -Width 18
        Set-OfficeExcelColumn -Column D -Width 15
        Set-OfficeExcelColumn -Column E -Width 18
        Set-OfficeExcelColumn -Column F -Width 62
        for ($row = 2; $row -le $lastRow; $row++) {
            Set-OfficeExcelCell -Address "C$row" -Value $rows[$row-2].DueDate.ToOADate() -NumberFormat 'yyyy-mm-dd'
            Set-OfficeExcelCell -Address "D$row" -Value ($rows[$row-2].Progress / 100.0) -NumberFormat '0%'
            Set-OfficeExcelCell -Address "E$row" -Formula "IF(D$row=1,`"Done`",IF(C$row<Review!`$B`$2,`"Overdue`",`"On track`"))"
            Set-OfficeExcelRow -Row $row -WrapText $true
        }
        ExcelValidation -Type Decimal -Range "D2:D$lastRow" -Operator Between -Value 0 -SecondValue 1 -NoBlank -ErrorTitle 'Progress from 0% to 100%' -ErrorMessage 'Enter a percentage from 0% to 100%.'
        Set-OfficeExcelPageSetup -Orientation Landscape -FitToWidth 1 -FitToHeight 0 -RepeatRows '1:1' -PrintArea "A1:F$lastRow"
    }
}

$reviewRows = $rows | Select-Object Milestone,Owner,
    @{Name='Due';Expression={$_.DueDate.ToString('yyyy-MM-dd')}},
    @{Name='Progress';Expression={"$($_.Progress)%"}},Status
New-OfficeWord -Path $docx {
    WordHeader { WordParagraph -Text "DELIVERY | $reviewContext | $($snapshotDate.ToString('yyyy-MM-dd'))" }
    WordFooter { WordPageNumber -IncludeTotal }
    WordParagraph { Set-OfficeWordParagraph -SpacingAfter 12 -KeepWithNext:$true; WordText 'Project delivery review' -Bold -Size 25 -Color '17365D' }
    WordParagraph -Text "$($done.Count) of $($rows.Count) milestones are complete; $($overdue.Count) overdue milestone(s) need an owner decision at $($snapshotDate.ToString('yyyy-MM-dd'))."
    WordParagraph -Style Heading1 { WordText 'Decisions and recovery actions'; Set-OfficeWordParagraph -KeepWithNext:$true -SpacingBefore 12 -SpacingAfter 6 }
    WordList -Style Bulleted {
        foreach ($item in $overdue) {
            $decision = WordListItem -Text "$($item.Owner) | $($item.Milestone): $($item.NextAction)." -PassThru
            Set-OfficeWordParagraph -Paragraph $decision -KeepLinesTogether:$true
        }
        if (-not $overdue.Count) { WordListItem -Text 'No overdue milestones. Confirm the next due dates and acceptance evidence with their owners.' }
    }
    WordParagraph { WordText 'Review owner: __________________  Decision: __________________'; Set-OfficeWordParagraph -SpacingBefore 12 }
    WordParagraph -Style Heading1 { WordText 'Milestone position'; Set-OfficeWordParagraph -KeepWithNext:$true -SpacingBefore 12 -SpacingAfter 6 }
    $table = WordTable -InputObject $reviewRows -Style GridTable4Accent1 -Layout AutoFitToWindow -PassThru {
        WordTableCondition -FilterScript { $_.Status -eq 'Overdue' } -BackgroundColor '#FFF4D6'
    }
    $table.RepeatHeaderRow = $true
    foreach ($tableRow in $table.Rows) { $tableRow.AllowRowBreakAcrossPages = $false }
    $table | Get-OfficeWordTableCell | ForEach-Object {
        $_.PaddingTop = [OfficeIMO.OfficeLength]::Centimeters(0.12); $_.PaddingBottom = [OfficeIMO.OfficeLength]::Centimeters(0.12)
        $_.PaddingLeft = [OfficeIMO.OfficeLength]::Centimeters(0.16); $_.PaddingRight = [OfficeIMO.OfficeLength]::Centimeters(0.16)
    }
    WordParagraph -Text "${sampleNotice}Due today is on track; overdue means an incomplete milestone due before the snapshot date. Update the CSV and regenerate this review after changes. Record the review decision in the editable Word copy."
}
Convert-OfficeDocument -LiteralPath $docx -OutputPath $pdf -Route docx-pdf
#endregion
Get-Item -LiteralPath $xlsx,$docx,$pdf | Select-Object Name,Length
