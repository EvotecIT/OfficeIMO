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
$path = Join-Path $root 'native.accdb'
$copy = Join-Path $root 'import.accdb'
Copy-Item -LiteralPath $inputPath -Destination $copy
dotnet $probe --data-macros $inputPath $path
if ($LASTEXITCODE) { throw 'Creating the synthetic table data macros failed.' }
$hash = (Get-FileHash -LiteralPath $path).Hash
$groups = Join-Path $root 'groups.xml'
$contacts = Join-Path $root 'contacts.xml'
$reopened = Join-Path $root 'reopened.xml'
$app = New-Object -ComObject Access.Application
try {
    $app.AutomationSecurity = 3
    if ([int]$app.AutomationSecurity -ne 3) { throw 'Access did not disable active content.' }
    $app.OpenCurrentDatabase($path, $true)
    try {
        $app.SaveAsText(12, 'Contacts', $contacts)
        $app.SaveAsText(12, 'Groups', $groups)
    } finally { $app.CloseCurrentDatabase() }

    $prefix = '<DataMacros xmlns="http://schemas.microsoft.com/office/accessservices/2009/11/application"><DataMacro Event="AfterInsert"><Statements>'
    $suffix = '</Statements></DataMacro></DataMacros>'
    $edited = $prefix + '<Comment>Edited synthetic definition</Comment>' + $suffix
    $siblings = '</Statements></DataMacro><DataMacro Event="AfterUpdate"><Statements><Comment>Keep update</Comment></Statements></DataMacro><DataMacro Event="AfterDelete"><Statements><Comment>Keep delete</Comment>'
    $siblings += '</Statements></DataMacro><DataMacro Event="BeforeChange"><Statements><Action Name="SetLocalVar"><Argument Name="Name">NewSize</Argument><Argument Name="Value">42</Argument></Action><ConditionalBlock><If><Condition>[Id]=7</Condition><Statements><Action Name="RaiseError"><Argument Name="Number">5101</Argument><Argument Name="Description">Group &amp; item must match.</Argument></Action></Statements></If>'
    $siblings += '<Else><Statements><ConditionalBlock><If><Condition>[Id]&lt;0</Condition><Statements><Action Name="RaiseError"><Argument Name="Number">5110</Argument></Action></Statements></If>'
    $siblings += '<Else><Statements><Action Name="SetLocalVar"><Argument Name="Name">Fallback</Argument><Argument Name="Value">17</Argument></Action></Statements></Else></ConditionalBlock></Statements></Else></ConditionalBlock>'
    $siblings += '</Statements></DataMacro><DataMacro Event="BeforeDelete"><Statements>'
    foreach ($symbol in '=', '&lt;&gt;', '&lt;', '&lt;=', '&gt;', '&gt;=') {
        $siblings += '<ConditionalBlock><If><Condition>[Id]' + $symbol + '-2</Condition><Statements>'
        $siblings += '<Action Name="RaiseError"><Argument Name="Number">5102</Argument></Action></Statements></If></ConditionalBlock>'
    }
    $created = $prefix + '<Comment>Synthetic group</Comment><Action Name="SetLocalVar"><Argument Name="Name">BatchSize</Argument><Argument Name="Value">12</Argument></Action>' + $siblings + $suffix
    if (!(Get-Content -LiteralPath $contacts -Raw).Contains($edited) -or
        !(Get-Content -LiteralPath $groups -Raw).Contains($created)) {
        throw 'Access did not export the expected table, event, statement order and action arguments.'
    }

    # Import the exported definition into an existing named table with no macro. Never insert a row.
    $app.OpenCurrentDatabase($copy, $true)
    try { $app.LoadFromText(12, 'Groups', $groups) }
    finally { $app.CloseCurrentDatabase() }
    $app.OpenCurrentDatabase($copy, $true)
    try { $app.SaveAsText(12, 'Groups', $reopened) }
    finally { $app.CloseCurrentDatabase() }
    if (!(Get-Content -LiteralPath $reopened -Raw).Contains($created)) {
        throw 'The reimported group macro changed after the Access save and reopen.'
    }
    dotnet $probe --verify-data-macros $copy
    if ($LASTEXITCODE) { throw 'Reading the Access-imported definition failed.' }
    $changed = Join-Path $root 'changed.accdb'
    $export = Join-Path $root 'changed.xml'
    dotnet $probe --edit-table-events $copy $changed
    if ($LASTEXITCODE) { throw 'Editing table events after Access reimport failed.' }
    $app.OpenCurrentDatabase($changed, $true)
    try { $app.SaveAsText(12, 'Groups', $export) }
    finally { $app.CloseCurrentDatabase() }
    $expected = $created.Replace('<Comment>Synthetic group</Comment>', '').Replace('>12</Argument>', '>24</Argument>').Replace('>42</Argument>', '>57</Argument>')
    $expected = $expected.Replace('[Id]=7', '[Id]&gt;=8').Replace('>5101</Argument>', '>5103</Argument>').Replace('>17</Argument>', '>19</Argument>')
    if (!(Get-Content -LiteralPath $export -Raw).Contains($expected)) {
        throw 'The event edit lost a sibling or changed an action argument.'
    }
    [ordered]@{
        accessVersion = $app.Version
        macroAutomationSecurity = $app.AutomationSecurity
        nativeSha256 = $hash
        writerSha256 = (Get-FileHash -LiteralPath (Join-Path (Split-Path $probe) 'OfficeIMO.Access.dll')).Hash
        importedSha256 = (Get-FileHash -LiteralPath $copy).Hash
    } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $root 'data-macros.json') -Encoding utf8
} finally {
    $app.Quit(2)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
}
