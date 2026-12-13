# DAO treats an empty database name as a request for the interactive data source picker.
# Validate inside the same call that opens the file, even when the caller continues on errors.
function Open-AccessFixture {
    param(
        $Engine,
        [string] $Path,
        [switch] $Writable,
        [switch] $Exclusive,
        [string] $Connect
    )
    $ErrorActionPreference = 'Stop'
    if ($Path -notmatch '^[A-Za-z]:[\\/]' -or [IO.Path]::GetExtension($Path) -notin '.mdb', '.accdb') {
        throw 'DAO verification requires an absolute local MDB or ACCDB fixture path.'
    }
    $file = [IO.Path]::GetFullPath($Path)
    if (![IO.File]::Exists($file)) { throw "Missing DAO fixture '$file'." }
    if ($PSBoundParameters.ContainsKey('Connect')) {
        return ,$Engine.OpenDatabase($file, $Exclusive.IsPresent, !$Writable, $Connect)
    }
    return ,$Engine.OpenDatabase($file, $Exclusive.IsPresent, !$Writable)
}
