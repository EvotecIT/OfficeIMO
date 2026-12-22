<#
.SYNOPSIS
Builds the Tesseract executable that Studio for Windows ships, from pinned sources.
.DESCRIPTION
Writes Artifacts/Studio/Tesseract/<runtime>/ with tesseract.exe, English and page-direction data, the license of every
library linked into it and runtime.json, which lists versions and checksums. The output is never committed.
An unchanged recipe is not built again unless -Force is used. Needs Git, the Visual Studio C++ build tools,
and the Windows 10 or later SDK. Building win-arm64 also requires the ARM64 C++ tools.
#>
[CmdletBinding()]
param(
    [ValidateSet('win-x64', 'win-arm64')]
    [string[]] $Runtime = @('win-x64', 'win-arm64'),
    [string] $OutputRoot = (Join-Path $PSScriptRoot '../../../Artifacts/Studio/Tesseract'),
    # Sources and intermediate files. A short path avoids Windows path limits.
    [string] $WorkRoot = (Join-Path ([IO.Path]::GetTempPath()) 'oimo-tess'),
    [switch] $Force
)

$ErrorActionPreference = 'Stop'
if (-not $IsWindows) { throw 'The Windows text recognition runtime is built on Windows.' }

# vcpkg verifies the checksum of every source archive its ports name, so this commit pins all library versions.
$vcpkgCommit = '0cd8f102740ded67d1f23db399054666f3b95c90'
$languageCommit = '87416418657359cb625c412a48b6e1d6d41c29bd'
$languageData = [ordered]@{
    eng = '7d4322bd2a7749724879683fc3912cb542f19906c83bcc1a52132556427170b2'
    osd = '9cf5d576fcc47564f11265841e5ca839001e7e6f38ff7f7aacf46d15a96b00ff' # finds sideways and upside-down pages
}
$systemLibraries = '^(KERNEL32|ADVAPI32|USER32|GDI32|WS2_32|SHELL32|OLE32|bcrypt|ntdll)\.dll$'

function Invoke-Native([string] $Command, [string[]] $Arguments) {
    & $Command @Arguments | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "$Command failed with exit code $LASTEXITCODE." }
}

$recipeFiles = @($PSCommandPath, (Join-Path $PSScriptRoot 'vcpkg.json')) +
    @(Get-ChildItem (Join-Path $PSScriptRoot 'triplets') -File | Sort-Object Name | ForEach-Object FullName)
# Line endings differ between checkouts and must not count as a change.
$recipeText = ($recipeFiles | ForEach-Object { [IO.File]::ReadAllText($_).Replace("`r`n", "`n") }) -join "`n"
$recipe = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($recipeText))).ToLowerInvariant()

$OutputRoot = [IO.Path]::GetFullPath($OutputRoot)
$pending = @($Runtime | Where-Object {
    $manifestPath = Join-Path $OutputRoot "$_/runtime.json"
    $Force -or -not (Test-Path $manifestPath) -or
        (Get-Content $manifestPath -Raw | ConvertFrom-Json).recipe -ne $recipe -or
        -not (Test-Path (Join-Path $OutputRoot "$_/tesseract.exe"))
})
if ($pending.Count -eq 0) { Write-Host 'The text recognition runtime is up to date.'; return }

$vcpkgRoot = Join-Path $WorkRoot 'vcpkg'
New-Item -ItemType Directory -Force $WorkRoot | Out-Null
if (-not (Test-Path (Join-Path $vcpkgRoot '.git'))) {
    Invoke-Native git @('init', '--quiet', $vcpkgRoot)
    Invoke-Native git @('-C', $vcpkgRoot, 'remote', 'add', 'origin', 'https://github.com/microsoft/vcpkg.git')
}
Invoke-Native git @('-C', $vcpkgRoot, 'fetch', '--quiet', '--depth', '1', 'origin', $vcpkgCommit)
Invoke-Native git @('-C', $vcpkgRoot, 'checkout', '--quiet', '--force', $vcpkgCommit)
Invoke-Native (Join-Path $vcpkgRoot 'bootstrap-vcpkg.bat') @('-disableMetrics')
$vcpkg = Join-Path $vcpkgRoot 'vcpkg.exe'

foreach ($language in $languageData.Keys) {
    $file = Join-Path $WorkRoot "$language.traineddata"
    if ((Test-Path $file) -and (Get-FileHash $file -Algorithm SHA256).Hash -eq $languageData[$language]) { continue }
    Invoke-WebRequest "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/$languageCommit/$language.traineddata" -OutFile $file
    if ((Get-FileHash $file -Algorithm SHA256).Hash -ne $languageData[$language]) { throw "The '$language' language data does not match its pinned checksum." }
}

$visualStudio = & (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Installer/vswhere.exe') -latest -products '*' -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
if (-not $visualStudio) { throw 'The Visual Studio C++ build tools are required.' }
$dumpbin = Get-ChildItem (Join-Path $visualStudio 'VC/Tools/MSVC/*/bin/Hostx64/x64/dumpbin.exe') | Sort-Object FullName | Select-Object -Last 1
if (-not $dumpbin) { throw 'The Visual Studio C++ build tools are required.' }

$sdkRoot = Get-ItemPropertyValue 'HKLM:/SOFTWARE/Microsoft/Windows Kits/Installed Roots' -Name KitsRoot10
$manifestTool = Get-ChildItem (Join-Path $sdkRoot 'bin/*/x64/mt.exe') |
    Sort-Object { [version] $_.Directory.Parent.Name } | Select-Object -Last 1
if (-not $manifestTool) { throw 'The Windows SDK manifest tool (mt.exe) is required.' }

# Tesseract receives narrow file paths. Windows 10 version 1903 and later can use UTF-8 for this process.
$utf8Manifest = Join-Path $WorkRoot 'tesseract-utf8.manifest'
@'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<assembly manifestVersion="1.0" xmlns="urn:schemas-microsoft-com:asm.v1">
  <assemblyIdentity type="win32" name="OfficeIMO.Studio.Tesseract" version="1.0.0.0"/>
  <application>
    <windowsSettings>
      <activeCodePage xmlns="http://schemas.microsoft.com/SMI/2019/WindowsSettings">UTF-8</activeCodePage>
    </windowsSettings>
  </application>
</assembly>
'@ | Set-Content -LiteralPath $utf8Manifest -Encoding utf8NoBOM

foreach ($name in $pending) {
    $architecture = $name.Substring('win-'.Length)
    $triplet = "studio-$architecture-windows"
    $installed = Join-Path $WorkRoot "installed-$architecture"
    Invoke-Native $vcpkg @(
        'install', "--triplet=$triplet", '--host-triplet=x64-windows-release', "--overlay-triplets=$(Join-Path $PSScriptRoot 'triplets')",
        "--x-manifest-root=$PSScriptRoot", "--x-install-root=$installed", "--x-buildtrees-root=$(Join-Path $WorkRoot 'b')",
        '--clean-after-build', '--disable-metrics')

    $libraries = Join-Path $installed $triplet
    $executable = Join-Path $libraries 'tools/tesseract/tesseract.exe'
    $staging = Join-Path $OutputRoot "$name.new"
    if (Test-Path $staging) { Remove-Item $staging -Recurse -Force }
    New-Item -ItemType Directory -Force (Join-Path $staging 'tessdata'), (Join-Path $staging 'licenses') | Out-Null
    $stagedExecutable = Join-Path $staging 'tesseract.exe'
    Copy-Item -LiteralPath $executable -Destination $stagedExecutable
    # Merge the application's existing manifest and verify the DLLs on the executable we ship.
    Invoke-Native $manifestTool.FullName @('-nologo', "-inputresource:$executable;#1",
        '-manifest', $utf8Manifest, "-outputresource:$stagedExecutable;#1")

    $dependencyReport = & $dumpbin.FullName /nologo /dependents $stagedExecutable
    if ($LASTEXITCODE -ne 0) { throw 'dumpbin could not inspect tesseract.exe.' }
    $imports = @($dependencyReport | ForEach-Object Trim | Where-Object { $_ -match '^\S+\.dll$' })
    if ($imports.Count -eq 0) { throw 'The libraries used by tesseract.exe could not be read.' }
    $unexpected = @($imports | Where-Object { $_ -notmatch $systemLibraries })
    if ($unexpected) { throw "tesseract.exe needs libraries that Windows does not provide: $($unexpected -join ', ')." }

    foreach ($language in $languageData.Keys) { Copy-Item (Join-Path $WorkRoot "$language.traineddata") (Join-Path $staging 'tessdata') }

    $packageJson = & $vcpkg list "--x-install-root=$installed" '--x-json' | Out-String
    if ($LASTEXITCODE -ne 0) { throw 'vcpkg could not read the installed package list.' }
    $packages = @($packageJson | ConvertFrom-Json -AsHashtable |
        ForEach-Object Values | Where-Object { $_.triplet -eq $triplet -and $_.package_name -notlike 'vcpkg-*' } | Sort-Object { $_.package_name } |
        ForEach-Object {
            $license = Join-Path $libraries "share/$($_.package_name)/copyright"
            if (-not (Test-Path -LiteralPath $license -PathType Leaf) -or (Get-Item -LiteralPath $license).Length -eq 0) { throw "No license text was found for $($_.package_name)." }
            Copy-Item $license (Join-Path $staging "licenses/$($_.package_name).txt")
            [ordered]@{ name = $_.package_name; version = $_.version; portVersion = $_.port_version }
        })
    if ('tesseract' -notin $packages.name) { throw 'The list of linked libraries is incomplete.' }

    if ($architecture -eq [Runtime.InteropServices.RuntimeInformation]::OSArchitecture.ToString().ToLowerInvariant()) {
        $languages = & $stagedExecutable --list-langs --tessdata-dir (Join-Path $staging 'tessdata') 2>&1
        if ($LASTEXITCODE -ne 0 -or $languages -notcontains 'eng' -or $languages -notcontains 'osd') { throw 'The built executable did not find its language data.' }
    }

    [ordered]@{
        recipe = $recipe
        vcpkgCommit = $vcpkgCommit
        executableSha256 = (Get-FileHash $stagedExecutable -Algorithm SHA256).Hash.ToLowerInvariant()
        languageData = [ordered]@{ source = "tesseract-ocr/tessdata_fast@$languageCommit"; sha256 = $languageData }
        libraries = $packages
    } | ConvertTo-Json -Depth 4 | Set-Content (Join-Path $staging 'runtime.json') -Encoding utf8NoBOM

    $target = Join-Path $OutputRoot $name
    if (Test-Path $target) { Remove-Item $target -Recurse -Force }
    Move-Item $staging $target
    Write-Host ("{0}: {1:N1} MB" -f $name, ((Get-ChildItem $target -Recurse -File | Measure-Object Length -Sum).Sum / 1MB))
}
