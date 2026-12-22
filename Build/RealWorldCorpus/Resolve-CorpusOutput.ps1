# Resolves symbolic links in every existing segment, so a link cannot place the output inside the repository.
function Resolve-PhysicalPath([string] $Path) {
    $full = [System.IO.Path]::GetFullPath($Path)
    $root = [System.IO.Path]::GetPathRoot($full)
    $current = $root
    foreach ($segment in $full.Substring($root.Length).Split([System.IO.Path]::DirectorySeparatorChar, [StringSplitOptions]::RemoveEmptyEntries)) {
        $current = Join-Path $current $segment
        if (Test-Path -LiteralPath $current) {
            $target = [System.IO.Directory]::ResolveLinkTarget($current, $true)
            if ($null -ne $target) { $current = $target.FullName }
        }
    }
    return $current.TrimEnd([System.IO.Path]::DirectorySeparatorChar) + [System.IO.Path]::DirectorySeparatorChar
}

# The corpora are third-party files that are never committed, so their folder must be outside the repository.
function Resolve-CorpusOutput([string] $Path, [string] $RepositoryRoot) {
    $output = [System.IO.Path]::GetFullPath($Path)
    if ((Resolve-PhysicalPath $output).StartsWith((Resolve-PhysicalPath $RepositoryRoot), [StringComparison]::OrdinalIgnoreCase)) {
        throw "The output directory must be outside the repository: $output"
    }
    return $output
}
