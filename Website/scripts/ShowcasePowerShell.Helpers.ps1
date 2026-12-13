# Identifies the script a published PowerShell document was written by, whatever the line endings of the checkout.
function Get-ShowcaseScriptHash([string] $Path) {
    $code = [Text.Encoding]::UTF8.GetBytes([IO.File]::ReadAllText($Path).Replace("`r`n", "`n"))
    [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($code)).ToLowerInvariant()
}
