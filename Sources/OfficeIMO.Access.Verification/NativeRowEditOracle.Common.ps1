function Get-Sha256([string] $Path) {
    (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
}

function Get-ApplicationExports($Application, [string] $Path, [string] $OutputPrefix) {
    $Application.OpenCurrentDatabase($Path, $false)
    try {
        # SaveAsText reads the stored definitions without opening forms in runtime view or executing code.
        $exports = [ordered]@{}
        foreach ($object in @(
            @{ Type = 2; Name = 'FixtureForm' },
            @{ Type = 3; Name = 'FixtureReport' },
            @{ Type = 4; Name = 'FixtureMacro' },
            @{ Type = 5; Name = 'FixtureModule' }
        )) {
            $output = $OutputPrefix + '.' + $object.Name + '.txt'
            $Application.SaveAsText($object.Type, $object.Name, $output)
            $exports[$object.Name] = Get-Sha256 $output
        }

        $exports
    } finally {
        $Application.CloseCurrentDatabase()
    }
}
