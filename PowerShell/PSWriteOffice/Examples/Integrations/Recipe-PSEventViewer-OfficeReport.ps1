<#
.SYNOPSIS
Creates a Word/PDF incident brief and Excel event register from a bounded snapshot.
.DESCRIPTION
The default is synthetic data. -CollectLive reads recent local critical events, warnings
and errors with PSEventViewer. -Event accepts raw or typed Get-EVXEvent results.
Counts describe the retained records, not every event in the log.
.EXAMPLE
./Recipe-PSEventViewer-OfficeReport.ps1 -OutputDirectory ./Output/EventBrief
.EXAMPLE
./Recipe-PSEventViewer-OfficeReport.ps1 -CollectLive -MaxEvents 100 -OutputDirectory ./Output/LiveBrief
.EXAMPLE
$events = @(Get-EVXEvent -LogName System -Level 2,3 -TimePeriod Last24Hours -MaxEvents 100)
./Recipe-PSEventViewer-OfficeReport.ps1 -Event $events -OutputDirectory ./Output/SystemBrief
#>
[CmdletBinding()]
param(
    [string] $OutputDirectory,
    [object[]] $Event,
    [switch] $CollectLive,
    [ValidateNotNullOrEmpty()][string] $LogName = 'System',
    [ValidateRange(1, 1000)][int] $MaxEvents = 100
)

$ErrorActionPreference = 'Stop'
if (-not $OutputDirectory) { $OutputDirectory = Join-Path $PSScriptRoot 'Output/EventBrief' }
Import-Module PSWriteOffice -MinimumVersion 3.0.8 -ErrorAction Stop
if ($CollectLive -and $PSBoundParameters.ContainsKey('Event')) { throw 'Choose -Event or -CollectLive.' }
if ($CollectLive) {
    Import-Module PSEventViewer -MinimumVersion 4.0.1 -ErrorAction Stop
    $Event = @(Get-EVXEvent -LogName $LogName -Level 1,2,3 -TimePeriod Last24Hours -MaxEvents $MaxEvents -ReadMode Message)
    $scope = "Local $LogName critical/warning/error events / last 24 hours / newest $MaxEvents at most"
} elseif ($PSBoundParameters.ContainsKey('Event')) {
    $scope = "Provided event snapshot / first $MaxEvents records at most"
} else {
    $scope = 'Synthetic incident exercise / 11 October 2026'
    $Event = @(
        [pscustomobject]@{ TimeCreated = [datetime] '2026-10-11T08:10:00'; Id = 1001; ProviderName = 'Demo.Backup'; Level = 2; MachineName = 'DEMO-SRV01'; LogName = 'Application'; Message = 'The overnight backup did not complete.' }
        [pscustomobject]@{ TimeCreated = [datetime] '2026-10-11T08:12:00'; Id = 1001; ProviderName = 'Demo.Backup'; Level = 2; MachineName = 'DEMO-SRV01'; LogName = 'Application'; Message = 'The backup retry did not complete.' }
        [pscustomobject]@{ TimeCreated = [datetime] '2026-10-11T08:18:00'; Id = 2004; ProviderName = 'Demo.Inventory'; Level = 3; MachineName = 'DEMO-SRV02'; LogName = 'Application'; Message = 'The inventory queue is above its warning threshold.' }
        [pscustomobject]@{ TimeCreated = [datetime] '2026-10-11T08:25:00'; Id = 3002; ProviderName = 'Demo.Sync'; Level = 3; MachineName = 'DEMO-SRV02'; LogName = 'System'; Message = 'Synchronization completed after a retry.' }
    )
}
$records = @($Event | Select-Object -First $MaxEvents | ForEach-Object {
    # Typed rule results retain the same raw snapshot under SourceEvent.
    $envelope = $_.PSObject.Properties['SourceEvent']
    $source = if ($null -ne $envelope -and $null -ne $envelope.Value) { $envelope.Value } else { $_ }
    if (-not $source.TimeCreated -or -not $source.ProviderName -or $null -eq $source.Id -or $null -eq $source.Level) {
        throw 'Supply raw events with TimeCreated, Id, ProviderName and numeric Level, or typed results with that SourceEvent snapshot.'
    }
    $computer = $source.PSObject.Properties['MachineName']
    $log = $source.PSObject.Properties['LogName']
    $message = $source.PSObject.Properties['Message']
    [pscustomobject]@{
        TimeCreated = [datetime] $source.TimeCreated; EventId = [int] $source.Id
        Provider = [string] $source.ProviderName; Level = [int] $source.Level
        Computer = if ($computer) { [string] $computer.Value } else { '' }
        Log = if ($log) { [string] $log.Value } else { '' }
        Message = if ($message) { [string] $message.Value } else { '' }
    }
})
$computerCount = @($records | Where-Object Computer | Select-Object -ExpandProperty Computer -Unique).Count
$logCount = @($records | Where-Object Log | Select-Object -ExpandProperty Log -Unique).Count
$providerSummary = @($records | Group-Object Provider | Sort-Object Count -Descending | Select-Object -First 8 | ForEach-Object {
    [pscustomobject]@{ Provider = $_.Name; Records = $_.Count; Critical = @($_.Group | Where-Object Level -EQ 1).Count; Errors = @($_.Group | Where-Object Level -EQ 2).Count; Warnings = @($_.Group | Where-Object Level -EQ 3).Count }
})
$null = New-Item -ItemType Directory -Path $OutputDirectory -Force
$OutputDirectory = (Get-Item -LiteralPath $OutputDirectory).FullName
$docx = Join-Path $OutputDirectory 'EventIncidentBrief.docx'
$pdf = Join-Path $OutputDirectory 'EventIncidentBrief.pdf'
$xlsx = Join-Path $OutputDirectory 'EventRegister.xlsx'

New-OfficeWord -Path $docx {
    WordHeader -Type Default { WordParagraph -Text 'OPERATIONS / EVENT REVIEW' }
    WordFooter -Type Default { WordPageNumber -IncludeTotal }
    WordParagraph {
        Set-OfficeWordParagraph -SpacingAfter 12 -KeepWithNext:$true
        WordText 'Event incident brief' -Bold -Size 26 -Color '17365D'
    }
    WordParagraph -Text $scope
    WordParagraph {
        Set-OfficeWordParagraph -SpacingBefore 12 -SpacingAfter 10
        WordText "$($records.Count) retained records" -Bold -Size 18 -Color '9A3412'
    }
    WordParagraph -Text 'Use this snapshot to assign investigation. Event counts alone do not establish a root cause or service impact.'
    WordParagraph -Text "$computerCount named source computers / $logCount named source logs. The register preserves each record's source where supplied."
    if ($providerSummary.Count) {
        WordParagraph {
            Set-OfficeWordParagraph -SpacingBefore 16 -SpacingAfter 8 -KeepWithNext:$true
            WordText 'Most represented providers' -Bold -Size 15 -Color '17365D'
        }
        $table = WordTable -InputObject $providerSummary -Style GridTable4Accent1 -Layout AutoFitToWindow -PassThru
        $table | Get-OfficeWordTableCell | ForEach-Object {
            $_.PaddingTop = [OfficeIMO.OfficeLength]::Centimeters(0.14); $_.PaddingBottom = [OfficeIMO.OfficeLength]::Centimeters(0.14)
            $_.PaddingLeft = [OfficeIMO.OfficeLength]::Centimeters(0.16); $_.PaddingRight = [OfficeIMO.OfficeLength]::Centimeters(0.16)
        }
    } else { WordParagraph -Text 'No matching events were returned. The workbook records that empty result.' }
    WordParagraph {
        Set-OfficeWordParagraph -SpacingBefore 16 -SpacingAfter 8 -KeepWithNext:$true
        WordText 'Investigation handoff' -Bold -Size 15 -Color '17365D'
    }
    WordList -Style Numbered {
        WordListItem -Text 'Review source computers, logs, timestamps and full messages in the attached event register.'
        WordListItem -Text 'Confirm user impact and correlate the events with recent changes.'
        WordListItem -Text 'Assign an owner, record the findings and agree a follow-up time.'
    }
    WordParagraph {
        Set-OfficeWordParagraph -SpacingBefore 12
        WordText 'Only the top eight providers appear here. The workbook retains every record in this bounded snapshot. Review event messages before sharing them.' -Size 10 -Color '475569'
    }
}
Convert-OfficeDocument -Path $docx -To Pdf -OutputPath $pdf
New-OfficeExcel -Path $xlsx {
    ExcelSheet 'Events' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelCell -Address A1 -Value 'Event register'
        Set-OfficeExcelRow -Row 1 -Height 30 -Bold -Font 'Carlito'
        Set-OfficeExcelCell -Address A2 -Value $scope
        if ($records.Count) {
            ExcelTable -InputObject $records -Address A4 -Name EventRegister -TableStyle TableStyleMedium2
            for ($row = 5; $row -lt 5 + $records.Count; $row++) {
                Set-OfficeExcelCell -Row $row -Column 1 -Value $records[$row - 5].TimeCreated -NumberFormat 'yyyy-mm-dd hh:mm:ss.000'
                Set-OfficeExcelRow -Row $row -Height 30 -WrapText
            }
        } else { Set-OfficeExcelCell -Address A4 -Value 'No matching events returned.' }
        Set-OfficeExcelColumn -Column 1 -Width 32
        Set-OfficeExcelColumn -Column 2 -Width 12
        Set-OfficeExcelColumn -Column 3 -Width 26
        Set-OfficeExcelColumn -Column 4 -Width 8
        Set-OfficeExcelColumn -Column 5 -Width 22
        Set-OfficeExcelColumn -Column 6 -Width 18
        Set-OfficeExcelColumn -Column 7 -Width 60
        Set-OfficeExcelSheetView -FreezeRows 4
    }
}
Get-Item -LiteralPath $docx, $pdf, $xlsx | Select-Object Name, Length
