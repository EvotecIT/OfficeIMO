# The committed PSWriteOffice reference (help, command metadata, catalog and guide pages) is a release snapshot.
# The website build refreshes it before anything reads it; a plain checkout keeps the one from the last release.
# These functions tell the two apart and read the same facts from the module sources, so checks work in both.

function Get-PSWriteOfficeSnapshotState {
    <# Compares the committed reference with the module it is built from: PSWRITEOFFICE_ROOT when a build sets it, else this checkout. #>
    param([Parameter(Mandatory)][string] $SiteRoot)

    $SiteRoot = (Resolve-Path -LiteralPath $SiteRoot).Path
    $moduleRoot = if ([string]::IsNullOrWhiteSpace($env:PSWRITEOFFICE_ROOT)) { Join-Path (Split-Path -Parent $SiteRoot) 'PowerShell/PSWriteOffice' }
        else { (Resolve-Path -LiteralPath $env:PSWRITEOFFICE_ROOT).Path }
    $checkout = Import-PowerShellDataFile -LiteralPath (Join-Path $moduleRoot 'PSWriteOffice.psd1')
    $snapshot = Import-PowerShellDataFile -LiteralPath (Join-Path $SiteRoot 'data/apidocs/powershell/PSWriteOffice.psd1')
    $getCommands = { param($manifest) @(@($manifest.CmdletsToExport) + @($manifest.FunctionsToExport) | Where-Object { $_ -and $_ -ne '*' } | Sort-Object -Unique) }
    $current = @(& $getCommands $checkout)
    $documented = @(& $getCommands $snapshot)
    $newer = @($current | Where-Object { $documented -cnotcontains $_ })
    $gone = @($documented | Where-Object { $current -cnotcontains $_ })
    $isCurrent = $newer.Count -eq 0 -and $gone.Count -eq 0 -and $checkout.ModuleVersion -ceq $snapshot.ModuleVersion
    $message = if (-not $isCurrent) {
        "The committed PowerShell reference describes PSWriteOffice $($snapshot.ModuleVersion); this checkout has $($checkout.ModuleVersion). " +
        'That is expected between releases, so this check reads commands and help from the module sources instead. ' +
        "New since the reference: $(if ($newer) { $newer -join ', ' } else { 'none' }). " +
        "No longer exported: $(if ($gone) { $gone -join ', ' } else { 'none' })."
    }
    [pscustomobject]@{
        IsCurrent = $isCurrent
        ModuleRoot = $moduleRoot
        Module = $checkout
        Commands = $current
        Message = $message
    }
}

function Get-PSWriteOfficeCheckoutCatalog {
    <# Runs the module's own catalog producer, which reads its sources and needs no build. #>
    param([Parameter(Mandatory)][string] $ModuleRoot)

    $path = [IO.Path]::GetTempFileName()
    try {
        $null = & (Join-Path $ModuleRoot 'Build/Export-WebsiteDocumentationCatalog.ps1') -RepositoryRoot $ModuleRoot -OutputPath $path
        Get-Content -LiteralPath $path -Raw | ConvertFrom-Json -Depth 20
    } finally { Remove-Item -LiteralPath $path }
}

function Get-PSWriteOfficeCheckoutHelp {
    <# Synopsis, aliases, parameters and example count of each command, from its Markdown help and cmdlet class. #>
    param(
        [Parameter(Mandatory)][string] $ModuleRoot,
        [Parameter(Mandatory)][string[]] $Commands
    )

    $aliases = @{}
    foreach ($file in Get-ChildItem -LiteralPath (Join-Path $ModuleRoot 'Sources/PSWriteOffice') -Recurse -File -Filter '*.cs') {
        $source = [IO.File]::ReadAllText($file.FullName)
        foreach ($class in [regex]::Matches($source, '\[Cmdlet\(\s*(?:Verbs\w+\.)?"?(?<verb>\w+)"?\s*,\s*"(?<noun>\w+)"(?<attributes>.*?)\bclass\s', 'Singleline')) {
            $names = foreach ($alias in [regex]::Matches($class.Groups['attributes'].Value, '\[Alias\((?<names>[^)]*)\)')) {
                [regex]::Matches($alias.Groups['names'].Value, '"([^"]+)"') | ForEach-Object { $_.Groups[1].Value }
            }
            $aliases["$($class.Groups['verb'].Value)-$($class.Groups['noun'].Value)"] = @($names)
        }
    }

    $help = @{}
    foreach ($name in $Commands) {
        $path = Join-Path $ModuleRoot "Docs/$name.md"
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { continue }
        $text = [IO.File]::ReadAllText($path).Replace("`r`n", "`n")
        $parameters = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($parameter in [regex]::Matches($text, '(?ms)^### -(?<name>\w+)$.*?^Aliases: (?<aliases>[^\n]*)$')) {
            [void] $parameters.Add($parameter.Groups['name'].Value)
            foreach ($alias in $parameter.Groups['aliases'].Value -split '[,\s]+' | Where-Object { $_ -and $_ -ne 'None' }) { [void] $parameters.Add($alias) }
        }
        $help[$name] = [pscustomobject]@{
            Synopsis = [regex]::Match($text, '(?ms)^## SYNOPSIS\n(.*?)\n\n').Groups[1].Value.Trim()
            Aliases = @($aliases[$name] | Where-Object { $_ })
            Parameters = $parameters
            ExampleCount = [regex]::Matches($text, '(?m)^### EXAMPLE ').Count
        }
    }
    $help
}

function New-PSWriteOfficeCheckoutSite {
    <# Writes the catalog, guides, navigation and evidence that the website sync would produce from this checkout. #>
    param(
        [Parameter(Mandatory)][string] $SiteRoot,
        [Parameter(Mandatory)] $Snapshot,
        [Parameter(Mandatory)][string] $Destination
    )

    $docs = Join-Path $Destination 'content/docs'
    $api = Join-Path $Destination 'data/apidocs/powershell'
    New-Item -ItemType Directory -Path $docs, $api -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $Snapshot.ModuleRoot 'PSWriteOffice.psd1') -Destination $api
    Copy-Item -LiteralPath (Join-Path $SiteRoot 'content/docs/toc.json') -Destination $docs
    $source = Join-Path $Snapshot.ModuleRoot 'Website/content/project-docs/docs'
    Sync-DocumentationPages -Source $source -Destination (Join-Path $docs 'pswriteoffice')
    Sync-DocumentationToc -Source $source -TocPath (Join-Path $docs 'toc.json')
    $commit = & git -C $Snapshot.ModuleRoot rev-parse HEAD
    if ($LASTEXITCODE -ne 0) { throw 'The PSWriteOffice sources must be in a Git checkout.' }
    $generated = New-DocumentationCatalogSnapshot -RepositoryRoot $Snapshot.ModuleRoot -SourceCommit $commit -SourceRef $commit `
        -ExpectedVersion ([version] $Snapshot.Module.ModuleVersion) -ExpectedCommandCount $Snapshot.Commands.Count
    $catalogPath = Join-Path $Destination 'data/pswriteoffice_command_catalog.json'
    [IO.File]::WriteAllText($catalogPath, $generated.Content, [Text.UTF8Encoding]::new($false))
    Save-DocumentationCatalogEvidence -CatalogPath $catalogPath -EvidencePath (Join-Path $api 'documentation-manifest.json') `
        -SiteRootPath $Destination -Evidence $generated.Evidence
    $Destination
}
