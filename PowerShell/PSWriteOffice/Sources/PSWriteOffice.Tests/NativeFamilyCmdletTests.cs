using System.Management.Automation;
using System.Management.Automation.Runspaces;
using OfficeIMO.Epub;
using PSWriteOffice.Cmdlets.Access;

namespace PSWriteOffice.Tests;

[Collection(PowerShellRunspaceCollection.Name)]
public sealed class NativeFamilyCmdletTests {
    [Theory]
    [InlineData(".mdb", ".accdb")]
    [InlineData(".accdb", ".mdb")]
    public void AccessEditsRequireExplicitOpenAndSaveAndPreserveSourceOnConversion(string extension, string other) {
        InDirectory(directory => {
            using var runspace = CreateRunspace();
            var input = Path.Combine(directory, "source" + extension);
            var output = Path.Combine(directory, "copy" + other);
            runspace.SessionStateProxy.SetVariable("inputFile", input);
            runspace.SessionStateProxy.SetVariable("outputFile", output);
            using var shell = PowerShell.Create();
            shell.Runspace = runspace;
            shell.AddScript("""
                $ErrorActionPreference = 'Stop'
                $db = New-OfficeAccess -Path $inputFile
                try {
                    $table = $db | Add-OfficeAccessTable -Name Cities -PassThru
                    $table | Add-OfficeAccessColumn -Name Id -Type Int32 -PrimaryKey
                    $table | Add-OfficeAccessColumn -Name Name -MaxLength 60
                    @{Id = 1; Name = 'Original'} | Add-OfficeAccessRow -Table $table
                    $db | Save-OfficeAccess
                } finally { $db | Close-OfficeAccess }
                $db = Open-OfficeAccess -LiteralPath $inputFile
                try {
                    $table = $db | Get-OfficeAccessTable -Name Cities
                    $table | Set-OfficeAccessRow -Key 1 -InputObject @{Name = 'Changed'}
                    $table | Remove-OfficeAccessRow -Key 1 -WhatIf
                    Add-OfficeAccessRow -Table $table -Key 2 -InputObject @{Name = 'Delete me'}
                    $table | Remove-OfficeAccessRow -Key 2
                    ($db | Save-OfficeAccess -Path $outputFile -Assess).Status.ToString()
                    $db | Save-OfficeAccess -Path $outputFile -WhatIf
                    [System.IO.File]::Exists($outputFile)
                    $db | Save-OfficeAccess -Path $outputFile -ReportVariable saved
                    $saved.HasLoss
                } finally { $db | Close-OfficeAccess }
                Open-OfficeAccess -LiteralPath $outputFile {
                    Add-OfficeAccessRow -Table (Get-OfficeAccessTable Cities) -Key 3 -InputObject @{Name = 'From block'}
                }
                $stamp = (Get-Item -LiteralPath $outputFile).LastWriteTimeUtc = [datetime]'2020-01-01'
                Open-OfficeAccess -LiteralPath $outputFile { $null = Get-OfficeAccessTable Cities }
                try {
                    Open-OfficeAccess -LiteralPath $outputFile {
                        Get-OfficeAccessTable Cities | Remove-OfficeAccessRow -Key 3
                        throw 'Stop'
                    }
                } catch { $_.Exception.Message }
                (Get-Item -LiteralPath $outputFile).LastWriteTimeUtc -eq $stamp
                foreach ($path in @($inputFile, $outputFile)) {
                    $db = Open-OfficeAccess -LiteralPath $path -ReadOnly
                    try { ($db | Get-OfficeAccessRow -TableName Cities).Name }
                    finally { $db | Close-OfficeAccess }
                }
                """);
            var result = shell.Invoke();
            Assert.Empty(shell.Streams.Error); // HadErrors also counts the caught throw.
            Assert.Equal(new object[] { "Supported", false, false, "Stop", true, "Original", "Changed", "From block" },
                result.Select(item => item.BaseObject).ToArray());
        });
    }

    [Theory]
    [InlineData("Accdb", ".accdb")]
    [InlineData("Mdb", ".mdb")]
    public void AccessObjectsCreateNativeDatabaseAndStreamTypedRows(string format, string extension) {
        InDirectory(directory => {
            using var runspace = CreateRunspace();
            runspace.SessionStateProxy.SetVariable("outputPath", Path.Combine(directory, "contacts" + extension));
            using var shell = PowerShell.Create();
            shell.Runspace = runspace;
            shell.AddScript("""
                $database = New-OfficeAccess -Path $outputPath -Title Contacts
                try {
                    $table = $database | Add-OfficeAccessTable -Name Contacts -PassThru
                    $table | Add-OfficeAccessColumn -Name Id -Type AutoNumber
                    $table | Add-OfficeAccessColumn -Name DisplayName -MaxLength 120
                    $table | Add-OfficeAccessColumn -Name Enabled -Type Boolean
                    $table | Add-OfficeAccessColumn -Name Count -Type Int32
                    @(
                        [pscustomobject]@{ DisplayName = 'Ada'; Enabled = 'False'; Count = '2' }
                        @{ DisplayName = 'Grace'; Enabled = 'True'; Count = '3' }
                    ) | Add-OfficeAccessRow -Table $table
                    $database | Save-OfficeAccess -Path $outputPath -WhatIf
                    if (Test-Path -LiteralPath $outputPath) { throw 'WhatIf wrote a database' }
                    $database | Save-OfficeAccess -Path $outputPath
                } finally {
                    $database | Close-OfficeAccess
                }
                $saved = Get-Item -LiteralPath $outputPath | Open-OfficeAccess -MaxRows 2
                try {
                    $saved | Get-OfficeAccessRow -TableName Contacts -MaxRows 2
                } finally {
                    $saved | Close-OfficeAccess
                }
                """);
            var rows = shell.Invoke();
            AssertNoErrors(shell);
            Assert.Empty(shell.Streams.Warning);
            Assert.Equal(2, rows.Count);
            Assert.Equal("Ada", rows[0].Properties["DisplayName"].Value);
            Assert.Equal(false, rows[0].Properties["Enabled"].Value);
            Assert.Equal(2, rows[0].Properties["Count"].Value);
            Assert.Equal(true, rows[1].Properties["Enabled"].Value);
            Assert.Equal(1, rows[0].Properties["Id"].Value);
            Assert.Equal(2, rows[1].Properties["Id"].Value);
            using var limitedShell = PowerShell.Create();
            limitedShell.Runspace = runspace;
            limitedShell.AddScript("""
                $saved = Open-OfficeAccess -LiteralPath $outputPath -MaxRows 1
                try {
                    $saved | Get-OfficeAccessRow -TableName Contacts -MaxRows 1
                } finally {
                    $saved | Close-OfficeAccess
                }
                """);
            var partialRows = limitedShell.Invoke();
            AssertNoErrors(limitedShell);
            Assert.Equal(1, Assert.Single(partialRows).Properties["Id"].Value);
            Assert.Contains("partial", Assert.Single(limitedShell.Streams.Warning).Message, StringComparison.OrdinalIgnoreCase);

            using var native = OfficeIMO.Access.AccessDocument.Load(Path.Combine(directory, "contacts" + extension));
            Assert.Equal(format, native.Format.ToString());
        });
    }

    [Fact]
    public void EpubChaptersAndMetadataSurviveSaveAndPackageReadback() {
        InDirectory(directory => {
            using var runspace = CreateRunspace();
            string path = Path.Combine(directory, "handbook.epub");
            runspace.SessionStateProxy.SetVariable("outputPath", path);
            using var shell = PowerShell.Create();
            shell.Runspace = runspace;
            shell.AddScript("""
                $book = New-OfficeEpub -Path $outputPath -Title Operations -Language en -Author Example
                if (Test-Path -LiteralPath $outputPath) { throw 'Live creation wrote an EPUB' }
                $book | Add-OfficeEpubChapter -Title Opening -Text 'Safety & care'
                $book | Add-OfficeEpubChapter -Title Procedures -Markdown '# Procedure A'
                $book | Set-OfficeEpubDocumentProperty -Title 'Operations handbook'
                $book | Save-OfficeEpub -WhatIf
                if (Test-Path -LiteralPath $outputPath) { throw 'WhatIf wrote an EPUB' }
                $book | Save-OfficeEpub -ReportVariable evidence
                Get-Item -LiteralPath $outputPath | Open-OfficeEpub | Get-OfficeEpubChapter
                """);
            var chapters = shell.Invoke();
            AssertNoErrors(shell);
            Assert.Equal(2, chapters.Count);
            Assert.Contains(chapters, chapter => Assert.IsType<EpubChapter>(chapter.BaseObject).Title == "Opening");
            var saved = EpubPublication.Load(path);
            Assert.Equal("Operations handbook", saved.Title);
            Assert.Equal("Example", saved.Creator);
            Assert.Equal(2, saved.Spine.Count);
            Assert.False(Assert.IsType<EpubSaveReport>(PSObject.AsPSObject(runspace.SessionStateProxy.GetVariable("evidence")).BaseObject).HasLoss);
        });
    }

    private static Runspace CreateRunspace() {
        var state = InitialSessionState.CreateDefault();
        state.ImportPSModule(new[] { typeof(NewOfficeAccessCommand).Assembly.Location });
        var runspace = RunspaceFactory.CreateRunspace(state);
        runspace.Open();
        return runspace;
    }

    private static void AssertNoErrors(PowerShell shell) =>
        Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));

    private static void InDirectory(Action<string> action) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-families-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            action(directory);
        } finally {
            Directory.Delete(directory, true);
        }
    }
}
