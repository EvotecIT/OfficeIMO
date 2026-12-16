using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public sealed class RtfMergeDocumentSettingsRegressionTests {
    [Fact]
    public void AHeaderOnlySectionImportInvalidatesExistingPageCounts() {
        RtfDocument destination = RtfDocument.Create();
        destination.AddParagraph("Destination");
        destination.Properties.NumberOfPages = 1;
        RtfDocument source = RtfDocument.Create();
        source.AddHeader().AddParagraph("Imported header");

        var result = destination.AppendDocument(source, new RtfDocumentMergeOptions { PreserveSections = true });
        Assert.Equal(2, destination.Sections.Count);
        Assert.Null(destination.Properties.NumberOfPages);
        Assert.Contains(result.Report.Diagnostics, item => item.Code == "RtfMergeStatisticsInvalidated");
        Assert.Throws<RtfConversionLossException>(() => result.Report.ThrowIfLoss());
    }

    [Fact]
    public void AppendReportsInvalidationOfCurrentDestinationAlternateHtml() {
        RtfDocument destination = RtfDocument.Parse(@"{\rtf1\ansi\fromhtml1{\*\htmltag <p>Original</p>}\htmlrtf1 Original\par}");
        Assert.True(destination.IsHtmlEncapsulationCurrent);
        RtfDocument source = RtfDocument.Create();
        source.AddParagraph("Appended");

        var result = destination.AppendDocument(source);
        Assert.False(destination.IsHtmlEncapsulationCurrent);
        Assert.Contains(result.Report.Diagnostics, item => item.Code == "RtfMergeHtmlEncapsulationOmitted");
        Assert.Throws<RtfConversionLossException>(() => result.Report.ThrowIfLoss());
    }

    [Fact]
    public void AnEmptyDestinationAdoptsSourceGlobalSettingsButACompositeReportsConflicts() {
        RtfDocument source = RtfDocument.Create();
        source.Settings.DefaultTabWidthTwips = 360;
        source.Settings.DifferentOddAndEvenPages = true;
        source.Settings.ReadOnlyProtection = true;
        source.AddParagraph("Imported\tcontent");
        RtfDocument empty = RtfDocument.Create();
        empty.AppendDocument(source).Report.ThrowIfLoss();
        Assert.Equal(360, empty.Settings.DefaultTabWidthTwips);
        Assert.True(empty.Settings.DifferentOddAndEvenPages);
        Assert.True(empty.Settings.ReadOnlyProtection);

        RtfDocument destination = RtfDocument.Create();
        destination.Settings.DefaultTabWidthTwips = 720;
        destination.Settings.DifferentOddAndEvenPages = false;
        destination.Settings.ReadOnlyProtection = false;
        destination.AddParagraph("Destination");
        var result = destination.AppendDocument(source, new RtfDocumentMergeOptions { PreserveSections = true });
        var loss = Assert.Single(result.Report.NativeDiagnostics, item => item.Code == "RtfMergeDocumentSettingsFlattened");
        Assert.Equal(3, loss.Count);
        Assert.Throws<RtfConversionLossException>(() => result.Report.ThrowIfLoss());
        Assert.Equal(720, destination.Settings.DefaultTabWidthTwips);
        Assert.False(destination.Settings.DifferentOddAndEvenPages);
        Assert.False(destination.Settings.ReadOnlyProtection);
        Assert.True(source.Settings.ReadOnlyProtection);
    }

    [Fact]
    public void AppendInvalidatesAggregateCountsOnlyWhenCombiningContent() {
        RtfDocument source = RtfDocument.Create();
        source.AddParagraph("Two words");
        source.Properties.NumberOfWords = 2;
        RtfDocument destination = RtfDocument.Create();
        destination.AddParagraph("One");
        destination.Properties.NumberOfPages = 1;
        destination.Properties.NumberOfWords = 1;
        destination.Properties.NumberOfCharacters = 3;
        destination.Properties.NumberOfCharactersWithSpaces = 3;
        var result = destination.AppendDocument(source);
        Assert.Contains(result.Report.NativeDiagnostics, item => item.Code == "RtfMergeStatisticsInvalidated" && item.Action == RtfConversionAction.Omitted);
        Assert.Null(destination.Properties.NumberOfPages);
        Assert.Null(destination.Properties.NumberOfWords);
        Assert.Null(destination.Properties.NumberOfCharacters);
        Assert.Null(destination.Properties.NumberOfCharactersWithSpaces);
        Assert.Equal(2, source.Properties.NumberOfWords);
        RtfDocument empty = RtfDocument.Create();
        empty.AppendDocument(source).Report.ThrowIfLoss();
        Assert.Equal(2, empty.Properties.NumberOfWords);
    }

    [Fact]
    public void FlatteningRootPageSetupAndAlternateHtmlIsExplicitInTheMergeReport() {
        RtfDocument source = RtfDocument.Parse(@"{\rtf1\ansi\fromhtml1{\*\htmltag <p>Alternate</p>}\htmlrtf1 Body\par}");
        source.PageSetup.MarginLeftTwips = 2880;
        var result = RtfDocument.Create().AppendDocument(source);
        Assert.Contains(result.Report.NativeDiagnostics, item => item.Code == "RtfMergeDocumentPageSetupOmitted" && item.Action == RtfConversionAction.Omitted);
        Assert.Contains(result.Report.NativeDiagnostics, item => item.Code == "RtfMergeHtmlEncapsulationOmitted" && item.Action == RtfConversionAction.Omitted);
        Assert.Throws<RtfConversionLossException>(() => result.Report.ThrowIfLoss());
    }
}
