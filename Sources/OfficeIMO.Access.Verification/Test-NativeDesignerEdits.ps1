param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory
)

$ErrorActionPreference = 'Stop'
if ($env:OS -ne 'Windows_NT') { throw 'Independent designer verification needs Windows Access and DAO.' }
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh directory for synthetic designer evidence.' }
New-Item -ItemType Directory -Path $root | Out-Null
$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
dotnet build (Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj') -c Release --artifacts-path $build
if ($LASTEXITCODE) { throw 'The verification consumer build failed.' }
$probe = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'
$inputPath = Join-Path $PSScriptRoot '../OfficeIMO.Access.Tests/Fixtures/Designer/designer-ace12.accdb'
$path = Join-Path $root 'edited.accdb'
dotnet $probe --edit-designer $inputPath $path
if ($LASTEXITCODE) { throw 'Designer editing failed.' }

$simple = Join-Path $root 'captions.accdb'
dotnet $probe --edit-captions (Join-Path $PSScriptRoot '../OfficeIMO.Access.Tests/Fixtures/Application/objects-ace12.accdb') $simple
if ($LASTEXITCODE) { throw 'Caption editing failed.' }
$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.AutomationSecurity = 3
    if ([int]$app.AutomationSecurity -ne 3) { throw 'Access did not disable active content.' }
    $app.OpenCurrentDatabase($simple, $true)
    try {
        $app.DoCmd.OpenForm('FixtureForm',1)
        if ($app.Forms.Item('FixtureForm').Caption -cne 'Directory') { throw 'ACE 12 form mismatch.' }
        $app.DoCmd.Close(2,'FixtureForm',2)
        $app.DoCmd.OpenReport('FixtureReport',1)
        if ($app.Reports.Item('FixtureReport').Caption -cne 'Summary') { throw 'ACE 12 report mismatch.' }
        $app.DoCmd.Close(3,'FixtureReport',2)
    } finally { $app.CloseCurrentDatabase() }
    $before = (Get-FileHash -LiteralPath $path).Hash
    foreach ($phase in 'initial','reopened') {
        $app.OpenCurrentDatabase($path, $true)
        try {
            $app.SaveAsText(2,'BoundForm1',(Join-Path $root "$phase-form.txt"))
            $text = Get-Content -LiteralPath (Join-Path $root "$phase-form.txt") -Raw
            if ($text -notmatch '(?s)OnClickEmMacro = Begin.*?Action ="Beep".*?Action ="MsgBox"\s+Argument ="Hello"\s+Argument ="-1"\s+Argument ="0"\s+End.*?Action ="Hourglass"\s+Argument ="-1".*?Action ="ShowAllRecords".*?Action ="GoToPage"\s+Argument ="3"\s+Argument ="120"\s+Argument ="240".*?Action ="FindNext".*?Action ="Hourglass"\s+Argument ="0".*?Action ="StopMacro"') {
                throw "Embedded Click actions changed during $phase."
            }
            $app.SaveAsText(3,'BoundReport',(Join-Path $root "$phase-report.txt"))
            $app.DoCmd.OpenForm('BoundForm1',1)
            $form = $app.Forms.Item('BoundForm1')
            try {
                if ($form.Caption -cne 'Customer directory' -or
                    $form.Controls.Item('Title1').Caption -cne 'Customer identifier' -or
                    $form.Controls.Item('Title1').OnClick -cne '[Embedded Macro]' -or
                    $form.Controls.Item('DisplayName1').ControlSource -cne 'Id') {
                    throw "Form mismatch on $phase inspection."
                }
                if ($phase -eq 'initial') { $app.DoCmd.Save(2,'BoundForm1') }
            } finally {
                $app.DoCmd.Close(2,'BoundForm1',2)
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($form)
            }
            $app.DoCmd.OpenReport('BoundReport',1)
            $report = $app.Reports.Item('BoundReport')
            try {
                if ($report.Caption -cne 'Customer summary' -or $report.Controls.Item('Label0').Caption -cne 'Customer records') {
                    throw "Report mismatch on $phase inspection."
                }
                if ($phase -eq 'initial') { $app.DoCmd.Save(3,'BoundReport') }
            } finally {
                $app.DoCmd.Close(3,'BoundReport',2)
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($report)
            }
        } finally { $app.CloseCurrentDatabase() }
    }
    [ordered]@{
        accessVersion = $app.Version
        macroAutomationSecurity = $app.AutomationSecurity
        writerSha256 = (Get-FileHash -LiteralPath (Join-Path (Split-Path $probe) 'OfficeIMO.Access.dll')).Hash
        nativeSha256 = $before
        resavedSha256 = (Get-FileHash -LiteralPath $path).Hash
    } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $root 'designer.json') -Encoding utf8
} finally {
    if ($app) {
        $app.Quit(2)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    }
}
