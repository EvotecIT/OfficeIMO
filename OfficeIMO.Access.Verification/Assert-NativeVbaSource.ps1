function Assert-NativeVbaSource {
    param(
        [AllowEmptyString()][string] $Actual,
        [AllowEmptyString()][string] $Expected,
        [string] $Message
    )

    # Access's Module.Lines omits storage attributes. Allow line-ending differences,
    # but preserve the exact text of every exposed source line.
    $actualSource = $Actual.Replace("`r`n", "`n").TrimEnd([char]10)
    $expectedSource = $Expected.Replace("`r`n", "`n") -replace '(?m)^Attribute [^\n]*(?:\n|\z)', ''
    if (-not [string]::Equals($actualSource, $expectedSource.TrimEnd([char]10), [StringComparison]::Ordinal)) {
        throw $Message
    }
}
