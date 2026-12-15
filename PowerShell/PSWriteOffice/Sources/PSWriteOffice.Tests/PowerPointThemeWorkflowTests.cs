using System.Management.Automation;
using System.Management.Automation.Runspaces;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Cmdlets.PowerPoint;

namespace PSWriteOffice.Tests;

[Collection(PowerShellRunspaceCollection.Name)]
public sealed class PowerPointThemeWorkflowTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExplicitThemeRestylesOnlyTheSelectedMastersThenAppliesOverrides(bool allMasters) {
        using var document = CreateTwoMasters();
        using var before = PowerPointSavedPackage.Open(document);
        string first = before.PresentationPart!.SlideMasterParts.First().SlideMaster!.OuterXml;
        SlideMasterPart selected = before.PresentationPart.SlideMasterParts.ElementAt(1);
        string beforeMaster = selected.SlideMaster!.OuterXml;
        string beforeLayout = selected.SlideLayoutParts.First().SlideLayout!.OuterXml;
        using var runspace = Open(); runspace.SessionStateProxy.SetVariable("deck", document);
        var result = Invoke(runspace, "$deck | Set-OfficePowerPointTheme -Theme Boardroom -Colors @{ Accent1 = 'magenta'; Accent2 = 'Accent3' } " +
            "-HeadingFont Cambria -BodyFont Calibri -Name 'Service Brief' -PassThru -Confirm:$false " +
            (allMasters ? "-AllMasters" : "-Master 2"));
        Assert.Same(document, Assert.Single(result).BaseObject);
        using var after = PowerPointSavedPackage.Open(document);
        SlideMasterPart restyled = after.PresentationPart!.SlideMasterParts.ElementAt(1);
        Assert.NotEqual(beforeMaster, restyled.SlideMaster!.OuterXml);
        Assert.NotEqual(beforeLayout, restyled.SlideLayoutParts.First().SlideLayout!.OuterXml);
        if (!allMasters) Assert.Equal(first, after.PresentationPart.SlideMasterParts.First().SlideMaster!.OuterXml);
        using var saved = PowerPointDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal("FF00FF", saved.GetThemeColor(OfficeColorRole.Accent1, 1)?.ToRgbHex());
        Assert.Equal(OfficeTheme.Boardroom.Palette.Accent3.ToRgbHex(), saved.GetThemeColor(OfficeColorRole.Accent2, 1)?.ToRgbHex(), ignoreCase: true);
        Assert.Equal("Cambria", saved.GetThemeFonts(1).MajorLatin);
        Assert.Equal("Calibri", saved.GetThemeFonts(1).MinorLatin);
        Assert.Equal("Service Brief", PowerPointTemplate.Inspect(saved).Masters[1].ThemeName);
        if (allMasters) Assert.Equal("FF00FF", saved.GetThemeColor(OfficeColorRole.Accent1)?.ToRgbHex());
        else {
            Assert.NotEqual("FF00FF", saved.GetThemeColor(OfficeColorRole.Accent1)?.ToRgbHex());
        }
        Assert.Empty(saved.ValidateDocument());
    }

    [Fact]
    public void ColorAndFontOverridesKeepExistingLayoutGeometryAndWhatIfKeepsEveryPart() {
        using var document = CreateTwoMasters();
        using var runspace = Open(); runspace.SessionStateProxy.SetVariable("deck", document);
        string before = ReadMasterMarkup(document, theme: false);
        string theme = ReadMasterMarkup(document, theme: true);
        Assert.Empty(Invoke(runspace, "Set-OfficePowerPointTheme -Document $deck -Theme Dark -Name 'Ignored' -WhatIf"));
        Assert.Equal(before, ReadMasterMarkup(document, theme: false));
        Assert.Equal(theme, ReadMasterMarkup(document, theme: true));
        Assert.Empty(Invoke(runspace, "Set-OfficePowerPointTheme -Document $deck -Colors @{ Accent1 = '#FF00FF' } -BodyFont Calibri -BodyFontEastAsian 'MS Gothic' -Confirm:$false"));
        Assert.Equal(before, ReadMasterMarkup(document, theme: false));
        Assert.Equal("FF00FF", document.GetThemeColor(OfficeColorRole.Accent1)?.ToRgbHex());
        Assert.Equal("MS Gothic", document.GetThemeFonts().MinorEastAsian);
        Invoke(runspace, "Set-OfficePowerPointTheme -Document $deck -BodyFont Arial -ClearMissing -Confirm:$false");
        using var saved = PowerPointDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal("Arial", saved.GetThemeFonts().MinorLatin);
        Assert.True(string.IsNullOrEmpty(saved.GetThemeFonts().MinorEastAsian));
        Assert.Empty(saved.ValidateDocument());
    }

    [Theory]
    [InlineData("-Theme Dark -Colors @{ Accent1 = 'red'; Nonsense = 'blue' }")]
    [InlineData("-Theme Dark -Master 3")]
    [InlineData("-Colors @{ Accent1 = '#FF000080' }")]
    public void InvalidOverridesLeaveTheNativeThemeUnchanged(string parameters) {
        using var document = CreateTwoMasters();
        using var runspace = Open(); runspace.SessionStateProxy.SetVariable("deck", document);
        string before = ReadMasterMarkup(document, theme: true);
        using var shell = PowerShell.Create(); shell.Runspace = runspace;
        shell.AddScript("Set-OfficePowerPointTheme -Document $deck " + parameters + " -Confirm:$false");
        Exception? failure = Record.Exception(() => shell.Invoke());
        Assert.True(failure != null || shell.HadErrors);
        Assert.Equal(before, ReadMasterMarkup(document, theme: true));
    }

    private static string ReadMasterMarkup(PowerPointDocument document, bool theme) {
        using var saved = PowerPointSavedPackage.Open(document);
        SlideMasterPart master = saved.PresentationPart!.SlideMasterParts.First();
        return theme ? master.ThemePart!.Theme!.OuterXml : master.SlideMaster!.OuterXml;
    }

    private static PowerPointDocument CreateTwoMasters() {
        var document = PowerPointDocument.Create();
        document.AddSlideMaster("Second master");
        document.AddSlide();
        return document;
    }

    private static Runspace Open() {
        var state = InitialSessionState.CreateDefault();
        state.Commands.Add(new SessionStateCmdletEntry("Set-OfficePowerPointTheme", typeof(SetOfficePowerPointThemeCommand), null));
        var runspace = RunspaceFactory.CreateRunspace(state); runspace.Open(); return runspace;
    }
    private static System.Collections.ObjectModel.Collection<PSObject> Invoke(Runspace runspace, string script) {
        using var shell = PowerShell.Create(); shell.Runspace = runspace; shell.AddScript(script);
        var output = shell.Invoke();
        Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error.Select(error => error.ToString())));
        return output;
    }
}
