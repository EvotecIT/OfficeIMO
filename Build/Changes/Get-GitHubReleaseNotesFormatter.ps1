Import-Module PSPublishModule -MinimumVersion 3.0.214 -ErrorAction Stop
# Resolve the formatter in the module's isolated assembly context before publishing.
$assembly = (Get-Command PSPublishModule\Invoke-PowerForgeRelease).ImplementingType.Assembly
$powerForge = [System.Runtime.Loader.AssemblyLoadContext]::GetLoadContext($assembly).LoadFromAssemblyName('PowerForge')
$powerForge.GetType('PowerForge.GitHubReleaseNotes', $true)
