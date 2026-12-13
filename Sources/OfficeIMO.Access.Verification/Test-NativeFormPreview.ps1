param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory
)

$ErrorActionPreference = 'Stop'
if ($env:OS -ne 'Windows_NT') { throw 'Form geometry verification needs Windows Access.' }
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh directory for synthetic designer evidence.' }
New-Item -ItemType Directory -Path $root | Out-Null
$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
dotnet build (Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj') -c Release --artifacts-path $build
if ($LASTEXITCODE) { throw 'The verification consumer build failed.' }
$probe = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'
dotnet $probe --form-preview $root
if ($LASTEXITCODE) { throw 'Form preview creation failed.' }
$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.AutomationSecurity = 3
    if ([int]$app.AutomationSecurity -ne 3) { throw 'Access did not disable active content.' }
    $checks = foreach ($extension in 'mdb','accdb') {
        $path = Join-Path $root "stock.$extension"
        $expected = Get-Content -LiteralPath "$path.json" -Raw | ConvertFrom-Json
        $original = (Get-FileHash -LiteralPath $path).Hash
        $app.OpenCurrentDatabase($path, $true)
        try {
            $list = Get-Content -LiteralPath "$path.list.json" -Raw | ConvertFrom-Json
            $app.DoCmd.OpenForm('StockList',1)
            try {
                $form = $app.Forms.Item('StockList')
                $detail = $form.Section(0).Height
                $header = $form.Section(1).Height
                $footer = $form.Section(2).Height
                if ($form.DefaultView -ne 1 -or $form.Width -ne (20 * $list.Width) -or
                    $list.Frames.Count -ne 15 -or $form.Controls.Item('CurrentItem').ControlSource -cne 'Item' -or
                    $form.Controls.Item('Total').ControlSource -cne '=Sum([Units])' -or ($header + $detail * $list.Rows + $footer) -ne (20 * $list.Height) -or $form.Controls.Item('Available').ControlSource -cne 'InStock') {
                    throw "Unexpected continuous view in $extension."
                }
                foreach ($frame in $list.Frames) {
                    $control = $form.Section($frame.Section).Controls.Item($frame.Name)
                    $offset = switch ($frame.Section) {
                        1 { 0 }
                        0 { $header + $frame.Row * $detail }
                        2 { $header + $list.Rows * $detail }
                    }
                    if ($control.Left -ne (20 * $frame.X) -or ($control.Top + $offset) -ne (20 * $frame.Y) -or
                        $control.Width -ne (20 * $frame.Width) -or $control.Height -ne (20 * $frame.Height)) {
                        throw "Continuous drawing differs for $($frame.Name) on row $($frame.Row) in $extension."
                    }
                }
            } finally { $app.DoCmd.Close(2,'StockList',2) }
            $app.DoCmd.OpenForm('StockCard',1)
            try {
                $form = $app.Forms.Item('StockCard')
                if ($form.DefaultView -ne 0 -or $form.RecordSource -cne 'Batches' -or $form.Width -ne (20 * $expected.Width) -or
                    $form.Section(0).Height -ne (20 * $expected.Height) -or $form.Controls.Count -ne $expected.Frames.Count -or
                    $form.Controls.Item('Doubled').ControlSource -cne '=[Units]*2') { throw "Unexpected form in $extension." }
                foreach ($frame in $expected.Frames) {
                    $control = $form.Controls.Item($frame.Name)
                    if ($control.Left -ne (20 * $frame.X) -or $control.Top -ne (20 * $frame.Y) -or
                        $control.Width -ne (20 * $frame.Width) -or $control.Height -ne (20 * $frame.Height)) {
                        throw "Drawing differs from Access for $($frame.Name) in $extension."
                    }
                }
                [ordered]@{
                    format = $extension
                    databaseSha256 = $original
                    svgSha256 = (Get-FileHash -LiteralPath "$path.svg").Hash
                    continuousSvgSha256 = (Get-FileHash -LiteralPath "$path.list.svg").Hash
                    continuousFramesChecked = $list.Frames.Count
                    continuousRows = $list.Rows
                    controlsChecked = $form.Controls.Count
                    widthTwips = $form.Width
                    heightTwips = $form.Section(0).Height
                }
            } finally { $app.DoCmd.Close(2,'StockCard',2) }
        } finally { $app.CloseCurrentDatabase() }
    }
    [ordered]@{
        accessVersion = $app.Version
        macroAutomationSecurity = $app.AutomationSecurity
        writerSha256 = (Get-FileHash -LiteralPath (Join-Path (Split-Path $probe) 'OfficeIMO.Access.dll')).Hash
        geometry = $checks
    } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $root 'geometry.json') -Encoding utf8
} finally {
    if ($app) {
        $app.Quit(2)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    }
}
