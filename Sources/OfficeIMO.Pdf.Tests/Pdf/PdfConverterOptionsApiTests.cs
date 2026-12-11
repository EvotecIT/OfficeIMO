using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Pdf;
using Xunit;
using static OfficeIMO.Word.Pdf.WordPdfExportOptionsFluent;
using static OfficeIMO.Excel.Pdf.ExcelPdfExportOptionsFluent;
using static OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptionsFluent;
namespace OfficeIMO.Tests.Pdf;

public sealed class PdfConverterOptionsApiTests {
    [Fact]
    public void DirectAndComposedPdfOptionsUseUnambiguousStageNames() {
        Type html = typeof(OfficeIMO.Html.Pdf.HtmlPdfExportOptions);
        Type asciiDoc = typeof(OfficeIMO.AsciiDoc.Pdf.AsciiDocPdfExportOptions);
        Type latex = typeof(OfficeIMO.Latex.Pdf.LatexPdfExportOptions);

        Assert.Equal(typeof(PdfCreateOptions), html.GetProperty("PdfOptions")?.PropertyType);
        Assert.Null(html.GetProperty("DocumentOptions"));
        Assert.Equal(typeof(MarkdownPdfExportOptions), asciiDoc.GetProperty("MarkdownOptions")?.PropertyType);
        Assert.Equal(typeof(MarkdownPdfExportOptions), latex.GetProperty("MarkdownOptions")?.PropertyType);
        Assert.Null(asciiDoc.GetProperty("PdfOptions"));
        Assert.Null(latex.GetProperty("PdfOptions"));
    }

    [Fact]
    public void ConverterOptionsExposeExpectedResourceDefaults() {
        var markdown = new MarkdownPdfExportOptions();
        var word = new OfficeIMO.Word.Pdf.WordPdfExportOptions();
        var excel = new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions();
        var powerPoint = new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions();
        var html = new OfficeIMO.Html.Pdf.HtmlPdfExportOptions();
        var rtf = new OfficeIMO.Rtf.Pdf.RtfPdfExportOptions();
        var asciiDoc = new OfficeIMO.AsciiDoc.Pdf.AsciiDocPdfExportOptions();
        var latex = new OfficeIMO.Latex.Pdf.LatexPdfExportOptions();

        Assert.Equal(PdfTextFallbackFeatures.Default, markdown.PdfOptions.TextFallbacks);
        Assert.Equal(PdfTextFallbackFeatures.Default, word.TextFallbacks);
        Assert.Equal(PdfTextFallbackFeatures.Default, excel.TextFallbacks);
        Assert.Equal(PdfTextFallbackFeatures.Default, powerPoint.TextFallbacks);
        AssertResourceDefaults(markdown.PdfOptions.ResourcePolicy);
        AssertResourceDefaults(word.ResourcePolicy);
        AssertResourceDefaults(excel.ResourcePolicy);
        AssertResourceDefaults(powerPoint.ResourcePolicy);
        AssertResourceDefaults(html.ResourcePolicy, allowDocumentFonts: false);
        AssertResourceDefaults(rtf.PdfOptions.ResourcePolicy);
        AssertResourceDefaults(asciiDoc.MarkdownOptions.PdfOptions.ResourcePolicy);
        AssertResourceDefaults(latex.MarkdownOptions.PdfOptions.ResourcePolicy);
        AssertPortable(PdfResourcePolicy.CreatePortableDeterministic());
    }

    [Fact]
    public void MarkdownProfileMapsToSingleOptionsObject() {
        var options = new MarkdownPdfExportOptions {
            IncludeImages = true,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreateTrustedHost() }
        };
        options.Profile(PdfExportProfile.Faithful);

        MarkdownPdfExportOptions returned = options.Profile(PdfExportProfile.TextOnly);

        Assert.Same(options, returned);
        Assert.False(options.IncludeImages);
        Assert.True(options.PdfOptions.ResourcePolicy.AllowDataUris);
        Assert.True(options.PdfOptions.ResourcePolicy.AllowLocalFileAccess);
        Assert.True(options.PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding);
        Assert.Null(options.Theme);
        Assert.Equal(MarkdownPdfFrontMatterRenderMode.Hidden, options.FrontMatterRenderMode);
    }

    [Fact]
    public void MarkdownProfilesDoNotDependOnPreviouslyAppliedProfile() {
        var reused = new MarkdownPdfExportOptions();
        reused.Profile(PdfExportProfile.TextOnly).Profile(PdfExportProfile.Lightweight);
        var fresh = new MarkdownPdfExportOptions().Profile(PdfExportProfile.Lightweight);

        Assert.Equal(fresh.IncludeImages, reused.IncludeImages);
        Assert.Equal(fresh.Theme?.Name, reused.Theme?.Name);
        Assert.Equal(fresh.CreateOutlineFromHeadings, reused.CreateOutlineFromHeadings);
        Assert.Equal(fresh.FrontMatterRenderMode, reused.FrontMatterRenderMode);
    }

    [Fact]
    public void WordProfileMapsPrintReadyChoices() {
        var options = new OfficeIMO.Word.Pdf.WordPdfExportOptions {
            IncludePageNumbers = false,
            DefaultTableBorders = false
        };

        OfficeIMO.Word.Pdf.WordPdfExportOptions returned = options.Profile(PdfExportProfile.PrintReady);

        Assert.Same(options, returned);
        Assert.False(options.IncludePageNumbers);
        Assert.True(options.DefaultTableBorders);
    }

    [Fact]
    public void ExcelProfileMapsLightweightChoices() {
        var options = new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions {
            UseWorksheetImages = true,
            UseWorksheetCharts = true,
            UseWorksheetHyperlinks = true
        };

        OfficeIMO.Excel.Pdf.ExcelPdfExportOptions returned = options.Profile(PdfExportProfile.Lightweight);

        Assert.Same(options, returned);
        Assert.False(options.UseWorksheetHeaderFooterImages);
        Assert.False(options.UseWorksheetImages);
        Assert.False(options.UseWorksheetCharts);
        Assert.False(options.UseWorksheetHyperlinks);
        Assert.True(options.UseWorksheetCellStyles);
    }

    [Fact]
    public void ExcelProfilesDoNotDependOnPreviouslyAppliedProfile() {
        var reused = new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions();
        reused.Profile(PdfExportProfile.TextOnly).UseProfile(PdfExportProfile.PrintReady);
        var fresh = new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions().Profile(PdfExportProfile.PrintReady);

        Assert.Equal(GetExcelProfileState(fresh), GetExcelProfileState(reused));
    }

    [Fact]
    public void PowerPointProfileMapsTextOnlyChoices() {
        var options = new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions {
            IncludePictures = true,
            IncludeAutoShapes = true,
            IncludeCharts = true
        };

        OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions returned = options.Profile(PdfExportProfile.TextOnly);

        Assert.Same(options, returned);
        Assert.False(options.IncludePictures);
        Assert.False(options.IncludeAutoShapes);
        Assert.True(options.IncludeTextBoxes);
        Assert.True(options.IncludeTables);
        Assert.False(options.IncludeCharts);
    }

    [Fact]
    public void ConverterProfilesRejectUnknownValues() {
        var profile = (PdfExportProfile)999;

        Assert.Throws<ArgumentOutOfRangeException>(() => new MarkdownPdfExportOptions().Profile(profile));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeIMO.Word.Pdf.WordPdfExportOptions().Profile(profile));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions().Profile(profile));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions().Profile(profile));
    }

    [Fact]
    public void PdfOptionsTrackAndCloneExplicitFontSlots() {
        var defaults = new PdfCreateOptions();
        PdfCreateOptions defaultClone = defaults.Clone();

        Assert.False(defaults.HasExplicitDefaultFont);
        Assert.False(defaults.PageSetup.Header.HasExplicitStandardFont);
        Assert.False(defaults.PageSetup.Footer.HasExplicitStandardFont);
        Assert.False(defaultClone.HasExplicitDefaultFont);
        Assert.False(defaultClone.PageSetup.Header.HasExplicitStandardFont);
        Assert.False(defaultClone.PageSetup.Footer.HasExplicitStandardFont);

        var configured = new PdfCreateOptions {
            DefaultFont = PdfStandardFont.Courier,
            PageSetup = { Header = { StandardFont = PdfStandardFont.TimesRoman }, Footer = { StandardFont = PdfStandardFont.Helvetica } }
        };
        PdfCreateOptions configuredClone = configured.Clone();

        Assert.True(configured.HasExplicitDefaultFont);
        Assert.True(configured.PageSetup.Header.HasExplicitStandardFont);
        Assert.True(configured.PageSetup.Footer.HasExplicitStandardFont);
        Assert.True(configuredClone.HasExplicitDefaultFont);
        Assert.True(configuredClone.PageSetup.Header.HasExplicitStandardFont);
        Assert.True(configuredClone.PageSetup.Footer.HasExplicitStandardFont);
    }

    [Fact]
    public void PdfOptionsExposeAndClonePlannedFontFamilySubstitutions() {
        var options = new PdfCreateOptions()
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Portable Latin", [1]))
            .RegisterFontFamilySubstitution(
                "Source Sans",
                "Portable Latin",
                PdfFontFamilySubstitutionImpact.Compatible);

        PdfCreateOptions clone = options.Clone();
        PdfFontFamilySubstitution substitution = Assert.Single(options.FontFamilySubstitutions);
        PdfFontFamilySubstitution clonedSubstitution = Assert.Single(clone.FontFamilySubstitutions);

        Assert.Equal("Source Sans", substitution.SourceFontFamily);
        Assert.Equal("Portable Latin", substitution.TargetFontFamily);
        Assert.Equal(PdfFontFamilySubstitutionImpact.Compatible, substitution.Impact);
        Assert.True(options.HasNamedFontFamily("Source Sans"));
        Assert.True(clone.HasNamedFontFamily("Source Sans"));
        Assert.Equal(substitution.SourceFontFamily, clonedSubstitution.SourceFontFamily);
        Assert.Equal(substitution.TargetFontFamily, clonedSubstitution.TargetFontFamily);
        Assert.Equal(substitution.Impact, clonedSubstitution.Impact);
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            options.RegisterFontFamilySubstitution(
                "Unknown impact source",
                "Portable Latin",
                (PdfFontFamilySubstitutionImpact)999));

        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Source Sans", [2]));
        Assert.True(options.TryResolveNamedFontFace("Source Sans", bold: false, italic: false, out PdfNamedFontFace face));
        Assert.Equal("Portable Latin", face.FamilyName);
    }

    [Fact]
    public void UnresolvedFontFamilySubstitutionRemainsAWarning() {
        var options = new PdfCreateOptions()
            .RegisterFontFamilySubstitution(
                "Source Sans",
                "Missing Portable Latin",
                PdfFontFamilySubstitutionImpact.Compatible);

        PdfConversionWarning warning = options.CreateFontFamilySubstitutionWarning(
            "OfficeIMO.Tests",
            "FontFamilySubstituted",
            "document",
            "Source Sans",
            PdfStandardFont.Helvetica,
            resolvedFontFamily: null);

        Assert.Equal(PdfConversionWarningSeverity.Warning, warning.Severity);
        Assert.False(warning.Details.ContainsKey("plannedSubstitution"));
        Assert.DoesNotContain("Missing Portable Latin", warning.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ResolvedFallbackListSubstitutionUsesItsOwnImpactClassification() {
        const string resolvedFamily = "Portable Calibri";
        var options = new PdfCreateOptions()
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(resolvedFamily, [1]))
            .RegisterFontFamilySubstitution(
                "Primary",
                "Missing Primary",
                PdfFontFamilySubstitutionImpact.LayoutSensitive)
            .RegisterFontFamilySubstitution(
                "Calibri",
                resolvedFamily,
                PdfFontFamilySubstitutionImpact.Compatible);

        Assert.True(options.TryResolveFontFamilySubstitution(
            "Primary, Calibri",
            out PdfFontFamilySubstitution? substitution));
        Assert.Equal("Calibri", substitution!.SourceFontFamily);

        PdfConversionWarning warning = options.CreateFontFamilySubstitutionWarning(
            "OfficeIMO.Tests",
            "FontFamilySubstituted",
            "document",
            "Primary, Calibri",
            fallbackSlot: null,
            resolvedFontFamily: resolvedFamily);

        Assert.Equal(PdfConversionWarningSeverity.Information, warning.Severity);
        Assert.Equal(bool.TrueString, warning.Details["plannedSubstitution"]);
        Assert.Equal(PdfFontFamilySubstitutionImpact.Compatible.ToString(), warning.Details["substitutionImpact"]);
        Assert.Contains(resolvedFamily, warning.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("Missing Primary", warning.Message, StringComparison.Ordinal);
    }

    private static void AssertPortable(PdfResourcePolicy policy) {
        Assert.False(policy.AllowSystemFontEmbedding);
        Assert.False(policy.AllowDocumentFontEmbedding);
        Assert.False(policy.AllowLocalFileAccess);
        Assert.False(policy.AllowRemoteResourceResolution);
        Assert.True(policy.AllowDataUris);
        Assert.True(policy.AllowEmbeddedPackageResources);
    }

    private static void AssertResourceDefaults(PdfResourcePolicy policy, bool allowDocumentFonts = true) {
        Assert.True(policy.AllowSystemFontEmbedding);
        Assert.Equal(allowDocumentFonts, policy.AllowDocumentFontEmbedding);
        Assert.False(policy.AllowLocalFileAccess);
        Assert.False(policy.AllowRemoteResourceResolution);
        Assert.True(policy.AllowDataUris);
        Assert.True(policy.AllowEmbeddedPackageResources);
    }

    private static bool[] GetExcelProfileState(OfficeIMO.Excel.Pdf.ExcelPdfExportOptions options) => new[] {
        options.RespectWorkbookSheetVisibility,
        options.UseWorksheetPrintAreas,
        options.UseWorksheetPageSetup,
        options.UseWorksheetPrintTitleRows,
        options.UseWorksheetPageBreaks,
        options.UseWorksheetHeadersAndFooters,
        options.UseWorksheetHeaderFooterImages,
        options.UseWorksheetCellStyles,
        options.UseWorksheetHyperlinks,
        options.UseWorksheetImages,
        options.UseWorksheetCharts,
        options.UseWorksheetMergedCells,
        options.UseWorksheetColumnWidths,
        options.UseWorksheetRowHeights,
        options.RespectWorksheetHiddenRowsAndColumns,
        options.IncludeSheetHeadings
    };
}
