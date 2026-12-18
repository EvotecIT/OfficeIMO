using System.Management.Automation;
using System.Security;
using OfficeIMO;
using OfficeIMO.PowerPoint;

namespace PSWriteOffice.Tests;

public sealed partial class PowerPointContentWorkflowTests {
    [Fact]
    public void PresentationValidationUsesUnsavedNativeStateAndLeavesTheAssociatedFileUnchanged() {
        string path = Path.Combine(_root, "saved.pptx");
        using var document = CreateValidationDeck(); document.Save(path);
        byte[] original = File.ReadAllBytes(path);
        document.AddSlide().AddTitle("Unsaved second slide");
        using var runspace = Open(); runspace.SessionStateProxy.SetVariable("deck", document);
        using var shell = PowerShell.Create(); shell.Runspace = runspace;
        shell.AddScript("$deck | Get-OfficeDocumentInfo -Detailed -Options (New-OfficePowerPointInspectionOptions -Features)");
        var result = shell.Invoke();
        Assert.False(shell.HadErrors, Errors(shell));
        var report = Assert.IsType<PowerPointInspectionReport>(Assert.IsType<OfficeDocumentInfo>(Assert.Single(result).BaseObject).Details);
        Assert.Equal(2, report.Preflight!.SlideCount); Assert.NotNull(report.Features);
        Assert.Equal(original, File.ReadAllBytes(path));
        document.AddSlide(); Assert.Equal(3, document.Slides.Count);
    }

    [Theory]
    [InlineData("Get-OfficeDocumentInfo -Detailed -LiteralPath $path")]
    [InlineData("$file | Get-OfficeDocumentInfo -Detailed")]
    [InlineData("Get-OfficeDocumentInfo -Detailed -Path $pattern")]
    public void PresentationFileValidationResolvesLiteralAndWildcardInputsWithoutRetainingTheFile(string command) {
        string path = Path.Combine(_root, "review[1].pptx");
        using (var document = CreateValidationDeck()) document.Save(path);
        byte[] original = File.ReadAllBytes(path);
        using var runspace = Open();
        runspace.SessionStateProxy.SetVariable("path", path);
        runspace.SessionStateProxy.SetVariable("file", new FileInfo(path));
        runspace.SessionStateProxy.SetVariable("pattern", Path.Combine(_root, "review*.pptx"));
        using var shell = PowerShell.Create(); shell.Runspace = runspace; shell.AddScript(command);
        var result = shell.Invoke();
        Assert.False(shell.HadErrors, Errors(shell));
        Assert.Equal(1, Assert.IsType<PowerPointInspectionReport>(Assert.IsType<OfficeDocumentInfo>(Assert.Single(result).BaseObject).Details).Preflight!.SlideCount);
        Assert.Equal(original, File.ReadAllBytes(path));
        using var exclusive = File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        Assert.True(exclusive.Length > 0);
    }

    [Fact]
    public void PresentationValidationAcceptsSecurePasswordsWithoutChangingEncryptedSources() {
        string path = Path.Combine(_root, "protected.pptx");
        using (var document = CreateValidationDeck()) document.Save(path, new PowerPointSaveOptions { Password = "inspection-fixture" });
        byte[] original = File.ReadAllBytes(path);
        using var password = new SecureString();
        foreach (char character in "inspection-fixture") password.AppendChar(character);
        using var runspace = Open();
        runspace.SessionStateProxy.SetVariable("path", path); runspace.SessionStateProxy.SetVariable("password", password);
        using var shell = PowerShell.Create(); shell.Runspace = runspace;
        shell.AddScript("Get-OfficeDocumentInfo -Detailed -LiteralPath $path -Password $password");
        var result = shell.Invoke();
        Assert.False(shell.HadErrors, Errors(shell));
        Assert.Equal(1, Assert.IsType<PowerPointInspectionReport>(Assert.IsType<OfficeDocumentInfo>(Assert.Single(result).BaseObject).Details).Preflight!.SlideCount);
        Assert.Equal(original, File.ReadAllBytes(path));
        using var exclusive = File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
    }

    [Fact]
    public void PresentationValidationAcceptsNativePolicyHashtables() {
        using var document = CreateValidationDeck();
        using var runspace = Open(); runspace.SessionStateProxy.SetVariable("deck", document);
        using var shell = PowerShell.Create(); shell.Runspace = runspace;
        shell.AddScript("Get-OfficeDocumentInfo -Detailed -Document $deck -Options @{ ValidatePackage = $false; InspectPreflight = $false; InspectAccessibility = $false; InspectFeatures = $true }");
        var result = shell.Invoke();
        Assert.False(shell.HadErrors, Errors(shell));
        var report = Assert.IsType<PowerPointInspectionReport>(Assert.IsType<OfficeDocumentInfo>(Assert.Single(result).BaseObject).Details);
        Assert.Empty(report.PackageErrors); Assert.Null(report.Preflight); Assert.Null(report.Accessibility);
        Assert.NotNull(report.Features);
    }

    private static PowerPointDocument CreateValidationDeck() {
        var document = PowerPointDocument.Create(new PowerPointCreateOptions { PersistenceMode = OfficeDocumentPersistenceMode.Explicit });
        document.AddSlide().AddTitle("Saved review");
        return document;
    }
}
