# Sync-PSWriteOfficeApiDocs.ps1 builds the PSWriteOffice reference (help, command metadata, catalog and guide pages),
# and Git ignores it. The website build creates it before anything reads it; a plain checkout has none, or one from
# an earlier local build. These functions tell the cases apart and read the same facts from the module sources.

function Get-PSWriteOfficeSnapshotState {
    <# Compares the built reference, if there is one, with the module it is built from: PSWRITEOFFICE_ROOT when a build sets it, else this checkout. #>
    param([Parameter(Mandatory)][string] $SiteRoot)

    $SiteRoot = (Resolve-Path -LiteralPath $SiteRoot).Path
    $moduleRoot = if ([string]::IsNullOrWhiteSpace($env:PSWRITEOFFICE_ROOT)) { Join-Path (Split-Path -Parent $SiteRoot) 'PowerShell/PSWriteOffice' }
        else { (Resolve-Path -LiteralPath $env:PSWRITEOFFICE_ROOT).Path }
    $checkout = Import-PowerShellDataFile -LiteralPath (Join-Path $moduleRoot 'PSWriteOffice.psd1')
    $reference = Join-Path $SiteRoot 'data/apidocs/powershell'
    $isBuilt = @('PSWriteOffice.psd1', 'PSWriteOffice-Help.xml', 'command-metadata.json', 'bundle-manifest.json' |
        Where-Object { -not (Test-Path -LiteralPath (Join-Path $reference $_) -PathType Leaf) }).Count -eq 0
    $snapshot = if ($isBuilt) { Import-PowerShellDataFile -LiteralPath (Join-Path $reference 'PSWriteOffice.psd1') }
    # Writing only the guides refreshes the manifest, so the rest of the reference is current only when it was built with it.
    $matchesBundle = $isBuilt -and (Get-FileHash -LiteralPath (Join-Path $reference 'PSWriteOffice.psd1') -Algorithm SHA256).Hash -ieq
        (Get-Content -LiteralPath (Join-Path $reference 'bundle-manifest.json') -Raw | ConvertFrom-Json).components.manifest.sha256
    $getCommands = { param($manifest) @(@($manifest.CmdletsToExport) + @($manifest.FunctionsToExport) | Where-Object { $_ -and $_ -ne '*' } | Sort-Object -Unique) }
    $current = @(& $getCommands $checkout)
    $documented = @(if ($isBuilt) { & $getCommands $snapshot })
    $newer = @($current | Where-Object { $documented -cnotcontains $_ })
    $gone = @($documented | Where-Object { $current -cnotcontains $_ })
    $isCurrent = $matchesBundle -and $newer.Count -eq 0 -and $gone.Count -eq 0 -and $checkout.ModuleVersion -ceq $snapshot.ModuleVersion
    $message = if (-not $isBuilt) {
        'This checkout has no built PowerShell reference, so commands and help come from the module sources. ' +
        'Run Website/scripts/Sync-PSWriteOfficeApiDocs.ps1 to build it.'
    } elseif (-not $isCurrent) {
        "The built PowerShell reference is not from PSWriteOffice $($checkout.ModuleVersion), the version of this checkout, " +
        'so commands and help come from the module sources. Run Website/scripts/Sync-PSWriteOfficeApiDocs.ps1 to rebuild it. ' +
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

function Write-PSWriteOfficeDocumentation {
    <# Writes the catalog, guides, navigation and evidence from the module sources. This needs no module build. #>
    param(
        [Parameter(Mandatory)] $Snapshot,
        [Parameter(Mandatory)][string] $Destination
    )

    $docs = Join-Path $Destination 'content/docs'
    $api = Join-Path $Destination 'data/apidocs/powershell'
    New-Item -ItemType Directory -Path $docs, $api -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $Snapshot.ModuleRoot 'PSWriteOffice.psd1') -Destination $api -Force
    $source = Join-Path $Snapshot.ModuleRoot 'Website/content/project-docs/docs'
    Sync-DocumentationPages -Source $source -Destination (Join-Path $docs 'pswriteoffice')
    Sync-DocumentationToc -Source $source -TocPath (Join-Path $docs 'toc.json')
    $commit = & git -C $Snapshot.ModuleRoot rev-parse HEAD
    if ($LASTEXITCODE -ne 0) { throw 'The PSWriteOffice sources must be in a Git checkout.' }
    $generated = New-DocumentationCatalogSnapshot -RepositoryRoot $Snapshot.ModuleRoot -SourceCommit $commit -SourceRef $commit `
        -ExpectedVersion ([version] $Snapshot.Module.ModuleVersion) -ExpectedCommandCount $Snapshot.Commands.Count
    $catalogPath = Join-Path $Destination 'data/pswriteoffice_command_catalog.json'
    [IO.File]::WriteAllText($catalogPath, $generated.Content, [Text.UTF8Encoding]::new($false))
    $null = Update-PSWriteOfficeCommandCounts -SiteRootPath $Destination
    Save-DocumentationCatalogEvidence -CatalogPath $catalogPath -EvidencePath (Join-Path $api 'documentation-manifest.json') `
        -SiteRootPath $Destination -Evidence $generated.Evidence
}

function New-PSWriteOfficeCheckoutSite {
    <# Creates a temporary site with the documentation this checkout produces, for checks that must not change files. #>
    param(
        [Parameter(Mandatory)][string] $SiteRoot,
        [Parameter(Mandatory)] $Snapshot,
        [Parameter(Mandatory)][string] $Destination
    )

    $docs = Join-Path $Destination 'content/docs'
    New-Item -ItemType Directory -Path $docs -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $SiteRoot 'content/docs/toc.json') -Destination $docs
    Write-PSWriteOfficeDocumentation -Snapshot $Snapshot -Destination $Destination
    $Destination
}
