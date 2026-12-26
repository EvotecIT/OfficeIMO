<#
.SYNOPSIS
Installs, starts, upgrades and removes the Studio MSI on a disposable Windows computer.
.DESCRIPTION
Installs the previous release when one is given, upgrades it, checks that one product with the new version is left,
starts Studio, and removes it. Settings in the user profile must survive the upgrade and the removal. Then the new
version is installed and removed on its own. Needs administrator rights and changes the machine, so it refuses to run
where Studio is already installed.
#>
param(
    [Parameter(Mandatory)][string] $Installer,
    [Parameter(Mandatory)][ValidatePattern('^[0-9]+\.[0-9]+\.[0-9]+$')][string] $Version,
    [string] $PreviousInstaller,
    [string] $LogRoot = (Join-Path ([IO.Path]::GetTempPath()) 'studio-install')
)
$ErrorActionPreference = 'Stop'
$executable = Join-Path $env:ProgramFiles 'Evotec/OfficeIMO Studio/OfficeIMO.Studio.exe'
$settings = Join-Path $env:LOCALAPPDATA 'OfficeIMO/Studio'
$shortcut = Join-Path $env:ProgramData 'Microsoft/Windows/Start Menu/Programs/OfficeIMO Studio/OfficeIMO Studio.lnk'
New-Item -ItemType Directory -Path $LogRoot -Force | Out-Null

function Get-StudioProduct {
    @(Get-ItemProperty 'HKLM:/SOFTWARE/Microsoft/Windows/CurrentVersion/Uninstall/*' -ErrorAction SilentlyContinue |
        Where-Object { $_.PSObject.Properties['DisplayName'] -and $_.DisplayName -eq 'OfficeIMO Studio' })
}

function Invoke-Msi([string] $Action, [string] $Target, [string] $Name) {
    $log = Join-Path $LogRoot "$Name.log"
    $process = Start-Process msiexec.exe -ArgumentList "$Action `"$Target`" /qn /norestart /l*v `"$log`"" -Wait -PassThru
    if ($process.ExitCode -ne 0) {
        Get-Content -LiteralPath $log -Tail 60 | Out-Host
        throw "$Name failed with exit code $($process.ExitCode)."
    }
}

function Assert-Installed([string] $Expected) {
    $products = Get-StudioProduct
    if ($products.Count -ne 1 -or $products[0].DisplayVersion -ne $Expected) {
        throw "Expected only Studio $Expected, found '$($products.DisplayVersion -join ', ')'."
    }
    if (-not (Test-Path -LiteralPath $shortcut)) { throw 'The Start menu shortcut is missing.' }
    $signature = Get-AuthenticodeSignature -LiteralPath $executable
    if ($signature.Status -ne 'Valid') { throw "The installed program has no valid signature: $($signature.Status)." }
    Write-Host "Studio $Expected is installed."
}

function Test-Start {
    $process = Start-Process $executable -PassThru
    try {
        for ($second = 0; $second -lt 90; $second++) {
            Start-Sleep -Seconds 1
            $process.Refresh()
            if ($process.HasExited) { throw "Studio closed by itself with exit code $($process.ExitCode)." }
            if ($process.MainWindowHandle -ne 0 -and $second -ge 10) {
                Write-Host "Studio started and shows '$($process.MainWindowTitle)'."
                return
            }
        }
        throw 'Studio showed no window within 90 seconds.'
    } finally {
        if (-not $process.HasExited) { $process.Kill($true); $process.WaitForExit() }
    }
}

function Remove-Studio([string] $Name) {
    Invoke-Msi '/x' $Installer $Name
    if ((Get-StudioProduct).Count -ne 0 -or (Test-Path -LiteralPath $executable) -or (Test-Path -LiteralPath $shortcut)) {
        throw 'Removing Studio left files behind.'
    }
}

if ((Get-StudioProduct).Count -ne 0) { throw 'Studio is already installed here. Use a disposable computer.' }
if ($PreviousInstaller) {
    Invoke-Msi '/i' $PreviousInstaller 'install-previous'
    Test-Start
    $marker = Join-Path $settings 'install-check.txt'
    New-Item -ItemType Directory -Path $settings -Force | Out-Null
    Set-Content -LiteralPath $marker -Value 'kept'
    Invoke-Msi '/i' $Installer 'upgrade'
    Assert-Installed $Version
    Test-Start
    Remove-Studio 'remove-upgraded'
    if (-not (Test-Path -LiteralPath $marker)) { throw 'Upgrading or removing Studio deleted the user settings.' }
}
Invoke-Msi '/i' $Installer 'install'
Assert-Installed $Version
Test-Start
Remove-Studio 'remove'
Write-Host "Studio $Version passed the installation checks."
