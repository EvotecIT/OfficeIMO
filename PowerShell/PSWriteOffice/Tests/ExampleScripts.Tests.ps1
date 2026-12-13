BeforeDiscovery {
    $repoRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..')).Path
    $examplesRoot = Join-Path $repoRoot 'Examples'
    $exampleCases = Get-ChildItem -LiteralPath $examplesRoot -Recurse -File -Filter '*.ps1' |
        Sort-Object FullName |
        ForEach-Object {
            $relativePath = $_.FullName.Substring($repoRoot.Length)
            $relativePath = $relativePath.TrimStart([char[]] @(
                [System.IO.Path]::DirectorySeparatorChar,
                [System.IO.Path]::AltDirectorySeparatorChar
            ))

            @{
                Path = $_.FullName
                RelativePath = $relativePath
            }
        }

    $walkthroughCases = Get-ChildItem -LiteralPath (Join-Path $examplesRoot 'Walkthroughs') -File -Filter '*.ps1' |
        Sort-Object Name |
        ForEach-Object { @{ Name = $_.BaseName; Path = $_.FullName } }
}

Describe 'Repository example scripts' {
    It 'parses <RelativePath>' -ForEach $exampleCases {
        $tokens = $null
        $parseErrors = $null
        [System.Management.Automation.Language.Parser]::ParseFile(
            $Path,
            [ref] $tokens,
            [ref] $parseErrors
        ) | Out-Null

        @($parseErrors | ForEach-Object Message) | Should -BeNullOrEmpty
    }

    It 'writes every document <Name> promises' -ForEach $walkthroughCases {
        $promised = @([regex]::Matches((Get-Content -LiteralPath $Path -Raw), '\.\\(?<file>[\w-]+\.\w+)') |
            ForEach-Object { $_.Groups['file'].Value } | Select-Object -Unique)
        $promised | Should -Not -BeNullOrEmpty

        $folder = New-Item -ItemType Directory -Path (Join-Path $TestDrive $Name)
        Push-Location -LiteralPath $folder.FullName
        try {
            & $Path | Out-Null
            foreach ($file in $promised) {
                $file | Should -Exist
                (Get-Item -LiteralPath $file).Length | Should -BeGreaterThan 0
            }
        } finally {
            Pop-Location
        }
    }
}
