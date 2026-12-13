$ErrorActionPreference='Stop'
. "$PSScriptRoot/Open-AccessFixture.ps1"
$engine=[pscustomobject]@{Calls=0}
$engine|Add-Member ScriptMethod OpenDatabase {
    $this.Calls++
    [pscustomobject]@{Path=$args[0]; Exclusive=$args[1]; ReadOnly=$args[2]; Connect=$args[3]; Count=$args.Count}
}
foreach ($bad in @($null,'',' ','C:sample.mdb','relative.accdb','C:\nonexistent-fixture.accdb',$PSScriptRoot,$PSCommandPath)){
    $rejected=$false
    try {Open-AccessFixture $engine $bad} catch {$rejected=$true}
    if(!$rejected -or $engine.Calls){throw "Unexpected engine call for $bad"}
}
foreach($ext in 'mdb','accdb'){
    $path=Join-Path $env:TEMP "$([guid]::NewGuid()).$ext"
    [IO.File]::WriteAllBytes($path,[byte[]]@(1))
    try{
        $result=Open-AccessFixture $engine $path
        if($result.Path -cne $path -or $result.Exclusive -or !$result.ReadOnly -or $result.Count -ne 3){throw 'Default options'}
        $result=Open-AccessFixture $engine $path -Writable -Exclusive
        if(!$result.Exclusive -or $result.ReadOnly -or $result.Count -ne 3){throw 'Edit options'}
        $result=Open-AccessFixture $engine $path -Connect 'synthetic'
        if($result.Connect -cne 'synthetic' -or !$result.ReadOnly -or $result.Count -ne 4){throw 'Connect options'}
    }finally{Remove-Item -LiteralPath $path}
}
"PowerShell $($PSVersionTable.PSVersion) validated 8 invalid inputs and $($engine.Calls) valid calls."
