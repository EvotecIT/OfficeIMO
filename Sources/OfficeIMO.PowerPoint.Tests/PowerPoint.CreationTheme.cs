using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests;

public sealed class PowerPointCreationThemeTests {
    private static OfficeTheme CustomTheme => OfficeTheme.Default.WithPalette(
        OfficeTheme.Default.Palette.With(accent1: OfficeColor.Parse("123456"))).WithFonts(
        OfficeTheme.Default.Fonts.With(heading: OfficeTheme.Default.Fonts.Heading.With(family: "Georgia")));

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void CreationOverloadsWriteThemeToNativePartsAndReload(int destination) {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
        using var stream = new MemoryStream();
        try {
            var options = new PowerPointCreateOptions { Theme = CustomTheme };
            using (var document = destination switch {
                1 => PowerPointDocument.Create(path, options),
                2 => PowerPointDocument.Create(stream, options),
                _ => PowerPointDocument.Create(options)
            }) {
                document.AddSlide().AddTitle("Native theme");
                PowerPointPackageFixture.Inspect(document, savedPackage =>
                    Assert.Equal("123456", savedPackage.PresentationPart!.SlideMasterParts.First()
                        .ThemePart!.Theme.ThemeElements!.ColorScheme!.Accent1Color!.GetFirstChild<A.RgbColorModelHex>()!.Val!.Value));
                PowerPointPackageFixture.Inspect(document, savedPackage =>
                    Assert.Equal("Georgia", savedPackage.PresentationPart.SlideMasterParts.First()
                        .ThemePart!.Theme.ThemeElements!.FontScheme!.MajorFont!.LatinFont!.Typeface!.Value));
                if (destination == 0) document.Save(stream); else document.Save();
            }
            if (destination == 1) stream.Write(File.ReadAllBytes(path), 0, checked((int)new FileInfo(path).Length));
            stream.Position = 0;
            using var loaded = PowerPointDocument.Load(stream);
            PowerPointPackageFixture.Inspect(loaded, savedPackage =>
                Assert.Equal("123456", savedPackage.PresentationPart!.SlideMasterParts.First()
                    .ThemePart!.Theme.ThemeElements!.ColorScheme!.Accent1Color!.GetFirstChild<A.RgbColorModelHex>()!.Val!.Value));
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void NullThemeUsesCanonicalDefaultAndNeutralImportDoesNotOwnTheme() {
        using var authored = PowerPointDocument.Create();
        using var imported = PowerPointDocument.CreateForImport();
        Assert.True(authored.OwnsLayoutTheme);
        Assert.Same(OfficeTheme.Default, authored.BaseTheme);
        Assert.False(imported.OwnsLayoutTheme);
        const int p = OfficeXmlNamespaces.PresentationML;
        Assert.NotEqual(authored.PresentationPartRef.Root.Child(p, "defaultTextStyle").OuterXml(),
            imported.PresentationPartRef.Root.Child(p, "defaultTextStyle").OuterXml());
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void RepeatedCreationKeepsMutablePackagesAndThemesIndependent(int creation) {
        PowerPointDocument CreatePresentation() => creation switch {
            1 => PowerPointDocument.Create(new PowerPointCreateOptions { Theme = CustomTheme }),
            2 => PowerPointDocument.CreateForImport(),
            _ => PowerPointDocument.Create()
        };

        using var first = CreatePresentation();
        string? originalAccent = first.GetThemeColor(OfficeColorRole.Accent1)?.ToRgbHex();
        PowerPointSlideMaster firstMaster = Assert.Single(first.SlideMasters);
        byte[] originalMaster = firstMaster.PartRef.Root.OuterXml();
        DateTime oldCreated = new(2000, 1, 1, 0, 0, 0, DateTimeKind.Utc);
        firstMaster.Name = "First master";
        first.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("FF00FF"));
        first.Properties.Title = "First package";
        first.Properties.Created = oldCreated;
        first.ApplicationProperties.Company = "First company";
        first.AddSlide().AddTitle("First slide");

        using var second = CreatePresentation();
        Assert.Empty(second.Slides);
        Assert.Equal(originalAccent, second.GetThemeColor(OfficeColorRole.Accent1)?.ToRgbHex());
        Assert.Equal(originalMaster, Assert.Single(second.SlideMasters).PartRef.Root.OuterXml());
        Assert.True(string.IsNullOrEmpty(second.Properties.Title));
        Assert.NotEqual(oldCreated, second.Properties.Created);
        Assert.Equal(string.Empty, second.ApplicationProperties.Company);
        second.AddSlide().AddTitle("Second slide");

        using var firstStream = new MemoryStream();
        first.Save(firstStream);
        first.Dispose();
        using var secondStream = new MemoryStream();
        second.Save(secondStream);
        using var firstSaved = PowerPointDocument.Load(firstStream);
        using var secondSaved = PowerPointDocument.Load(secondStream);
        Assert.Equal("First slide", Assert.Single(firstSaved.Slides).TextBoxes.First().Text);
        Assert.Equal("FF00FF", firstSaved.GetThemeColor(OfficeColorRole.Accent1)?.ToRgbHex());
        Assert.Equal(oldCreated, firstSaved.Properties.Created?.ToUniversalTime());
        Assert.Equal("Second slide", Assert.Single(secondSaved.Slides).TextBoxes.First().Text);
        Assert.Equal(originalAccent, secondSaved.GetThemeColor(OfficeColorRole.Accent1)?.ToRgbHex());
        Assert.True(string.IsNullOrEmpty(secondSaved.Properties.Title));
        Assert.Equal(string.Empty, secondSaved.ApplicationProperties.Company);

        using var fresh = CreatePresentation();
        Assert.Empty(fresh.Slides);
        Assert.Equal(originalAccent, fresh.GetThemeColor(OfficeColorRole.Accent1)?.ToRgbHex());
        Assert.True(string.IsNullOrEmpty(fresh.Properties.Title));
        Assert.Empty(firstSaved.ValidateWithSchema());
        Assert.Empty(secondSaved.ValidateWithSchema());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TemplateStyleSurvivesUnlessThemeIsExplicitlyChosen(bool chooseTheme) {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
        try {
            using (var template = PowerPointDocument.CreateForImport()) {
                template.ThemeColorForAllMasters(OfficeColorRole.Accent1, OfficeColor.Parse("AB12CD"));
                template.Save(path);
            }
            byte[] original = File.ReadAllBytes(path);
            using var created = PowerPointDocument.Create(new PowerPointCreateOptions {
                Template = path, Theme = chooseTheme ? CustomTheme : null
            });
            PowerPointPackageFixture.Inspect(created, savedPackage =>
                Assert.Equal(chooseTheme ? "123456" : "AB12CD", savedPackage.PresentationPart!.SlideMasterParts.First()
                    .ThemePart!.Theme.ThemeElements!.ColorScheme!.Accent1Color!.GetFirstChild<A.RgbColorModelHex>()!.Val!.Value));
            Assert.Equal(chooseTheme, created.OwnsLayoutTheme);
            Assert.Equal(original, File.ReadAllBytes(path));
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ThemeEditsRepairMissingOrEmptyMasterThemeWithoutOpeningTheSdk(bool emptyPart) {
        using var author = PowerPointDocument.Create();
        author.AddSlide();
        using var fixture = new MemoryStream();
        PowerPointPackageFixture.WriteBytes(fixture, author.ToBytes());
        fixture.Position = 0;
        using (var package = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(fixture, true)) {
            var master = Assert.Single(package.PresentationPart!.SlideMasterParts);
            var theme = master.ThemePart!;
            if (emptyPart) {
                using Stream content = theme.GetStream(FileMode.Create, FileAccess.Write);
            } else {
                master.DeletePart(theme);
            }
        }

        fixture.Position = 0;
        using var loaded = PowerPointDocument.Load(fixture);
        loaded.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("334455"), 0);
        byte[] saved = loaded.ToBytes();
        using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
        Assert.Equal("334455", reopened.GetThemeColor(OfficeColorRole.Accent1, 0)?.ToRgbHex());
    }

    [Fact]
    public void ReadingLoadedThemeTokensDoesNotRewriteNativeStyleParts() {
        using var original = PowerPointDocument.CreateForImport();
        using var stream = new MemoryStream();
        original.Save(stream);
        stream.Position = 0;
        using var loaded = PowerPointDocument.Load(stream);
        PowerPointPartRef master = loaded.SlideMasters[0].PartRef;
        PowerPointPartRef themePart = master.RelatedPart(PowerPointPartRef.ThemeRelationshipType);
        byte[] before = master.Root.OuterXml();
        byte[] theme = themePart.Root.OuterXml();
        _ = loaded.LayoutTheme;
        loaded.AddSlide().AddChart(OfficeChartType.ColumnClustered, Data());
        Assert.False(loaded.OwnsLayoutTheme);
        Assert.Equal(before, master.Root.OuterXml());
        Assert.Equal(theme, themePart.Root.OuterXml());
    }

    [Fact]
    public void NeutralStreamImportRetainsExplicitSaveDestinationAndCallerStreamLifetime() {
        using var stream = new MemoryStream();
        using (var imported = PowerPointDocument.CreateForImport(stream)) {
            Assert.False(imported.OwnsLayoutTheme);
            imported.AddSlide();
            Assert.Equal(0L, stream.Length);
            imported.Save();
            Assert.True(stream.Length > 0L);
        }
        Assert.True(stream.CanWrite);
    }

    private static OfficeChartData Data() => new(new[] { "Q1", "Q2" }, new[] { new OfficeSeries("Revenue", new[] { 12D, 17D }) });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ThemeEditsReachNewSavedChartsAfterTheAuthoringCacheIsUsed(bool reopen) {
        OfficeTheme theme = CustomTheme.WithChartStyle(CustomTheme.ChartStyle.With(axisFontSize: OfficeLength.Points(17)));
        using var authored = PowerPointDocument.Create(new PowerPointCreateOptions { Theme = theme });
        authored.AddSlide();
        using var loaded = reopen ? PowerPointDocument.Load(new MemoryStream(authored.ToBytes())) : null;
        PowerPointDocument document = loaded ?? authored;
        var bounds = new PowerPointChartOptions { Left = OfficeLength.Points(40), Top = OfficeLength.Points(80),
            Width = OfficeLength.Points(160), Height = OfficeLength.Points(120) };
        document.Slides[0].AddChart(OfficeChartType.ColumnClustered, Data(), bounds);
        document.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("FF00FF"));
        document.ThemeColor(OfficeColorRole.Background2, OfficeColor.Parse("113355"));
        document.ThemeLatinFonts("Cambria", "Calibri");
        document.Slides[0].AddChart(OfficeChartType.ColumnClustered, Data(), bounds);
        using var saved = PowerPointDocument.Load(new MemoryStream(document.ToBytes()));
        using var inspected = PowerPointPackageFixture.Open(saved);
        var charts = inspected.PresentationPart!.SlideParts.Single().ChartParts.ToArray();
        Assert.Equal(2, charts.Length);
        Assert.Contains(charts, part => part.ChartSpace.OuterXml.Contains("FF00FF"));
        Assert.Equal("Cambria", saved.GetThemeFonts().MajorLatin);
        Assert.Equal("Calibri", saved.GetThemeFonts().MinorLatin);
        Assert.Equal("113355", document.GetTheme().Surfaces.Surface.ToRgbHex(), ignoreCase: true);
        // A palette/font edit must not reset an authored deck's unrelated chart tokens.
        if (!reopen) Assert.Equal(17, document.GetTheme().ChartStyle.AxisFontSize.ToPoints());
        Assert.Empty(saved.ValidateWithSchema());
    }

    [Theory]
    [InlineData("series")]
    [InlineData("point")]
    [InlineData("marker")]
    [InlineData("series-style")]
    [InlineData("point-hatch")]
    [InlineData("series-muted")]
    public void SemanticChartPaintIsResolvedAgainstTheDeckThemeBeforeNativeSerialization(string paint) {
        using var document = PowerPointDocument.Create(new PowerPointCreateOptions { Theme = CustomTheme });
        if (paint == "series-muted") document.ThemeColor(OfficeColorRole.TextMuted, OfficeColor.Parse("123456"));
        var series = new OfficeSeries("Revenue", new[] { 12D, 17D }) {
            Color = paint == "series" ? OfficeColor.Accent1 : paint == "series-muted" ? OfficeColor.TextMuted : null,
            PointColors = paint == "point" ? new OfficeColor?[] { OfficeColor.Accent1, null } : null,
            ShowMarkers = true,
            MarkerOutlineColor = paint == "marker" ? OfficeColor.Accent1 : null
        };
        if (paint == "series-style") series = series with { SeriesStyle = new OfficeChartPointStyle(fillColor: OfficeColor.Accent1) };
        if (paint == "point-hatch") series = series with { PointStyles = new OfficeChartPointStyle?[] {
            new(hatch: OfficeChartHatchPattern.Cross, hatchColor: OfficeColor.Accent1), null } };
        document.AddSlide().AddChart(paint == "marker" ? OfficeChartType.Line : OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "Q1", "Q2" }, new[] { series }));
        using var saved = PowerPointDocument.Load(new MemoryStream(document.ToBytes()));
        var native = PowerPointPackageFixture.ReadChartSpace(Assert.Single(saved.Slides.Single().Charts));
        Assert.Contains(native.Descendants<A.RgbColorModelHex>(), color => color.Val?.Value == "123456");
        Assert.Empty(saved.ValidateWithSchema());
    }

    [Fact]
    public void ChartCreationAndDataUpdatesUseTheSlidesOwnMasterTheme() {
        using var document = PowerPointDocument.Create();
        document.AddSlideMaster("Additional slide master");
        var data = new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
            new OfficeSeries("Revenue", new[] { 12D, 17D }) { Color = OfficeColor.Accent1 } });
        document.ApplyTheme(CustomTheme.WithName("Second master"), 1);
        document.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("654321"), 1);
        var chart = document.AddSlide(masterIndex: 1).AddChart(OfficeChartType.ColumnClustered, data);
        Assert.True(chart.TryGetOfficeSnapshot(out var initial));
        Assert.Equal("654321", initial.Data.Series[0].Color!.Value.ToRgbHex(), ignoreCase: true);
        document.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("123456"), 1);
        chart.UpdateData(data);
        using var saved = PowerPointDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.True(saved.Slides.Single().Charts.Single().TryGetOfficeSnapshot(out var updated));
        Assert.Equal("123456", updated.Data.Series[0].Color!.Value.ToRgbHex(), ignoreCase: true);
        Assert.Equal("Second master", saved.GetTheme(1).Name);
        Assert.Empty(saved.ValidateWithSchema());
    }

    [Fact]
    public void ApplyThemeOnLoadedDeckKeepsMasterAndLayoutContent() {
        using var stream = new MemoryStream();
        using (var author = PowerPointDocument.Create()) {
            author.AddSlide();
            author.Save(stream);
        }

        stream.Position = 0;
        using (var package = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(stream, true)) {
            var master = package.PresentationPart!.SlideMasterParts.First();
            master.SlideMaster.CommonSlideData!.ShapeTree!.Append(BrandShape(99U, "MasterBrand"));
            master.SlideMaster.CommonSlideData.Background!.BackgroundProperties!.RemoveAllChildren<A.SolidFill>();
            master.SlideMaster.CommonSlideData.Background.BackgroundProperties.PrependChild(new A.SolidFill(new A.RgbColorModelHex { Val = "ABCDEF" }));
            master.SlideMaster.Save();
            var layout = master.SlideLayoutParts.First(part => part.SlideLayout.CommonSlideData!.Name == "Title and Content");
            layout.SlideLayout.CommonSlideData!.ShapeTree!.Append(BrandShape(98U, "LayoutBrand"));
            layout.SlideLayout.Save();
        }

        stream.Position = 0;
        using var loaded = PowerPointDocument.Load(stream);
        string layoutsBefore;
        using (var original = PowerPointPackageFixture.Open(loaded)) {
            layoutsBefore = string.Concat(original.PresentationPart!.SlideMasterParts.First()
                .SlideLayoutParts.Select(part => part.SlideLayout.OuterXml));
        }
        loaded.ApplyTheme(CustomTheme);
        loaded.ApplyTheme(CustomTheme.WithName("Second pass"));

        Assert.False(loaded.OwnsLayoutTheme);
        using var saved = PowerPointDocument.Load(new MemoryStream(loaded.ToBytes()));
        using var persisted = PowerPointPackageFixture.Open(saved);
        var savedMaster = persisted.PresentationPart!.SlideMasterParts.First();
        Assert.Contains(savedMaster.SlideMaster.Descendants<DocumentFormat.OpenXml.Presentation.NonVisualDrawingProperties>(),
            shape => shape.Name == "MasterBrand");
        Assert.Equal("ABCDEF", savedMaster.SlideMaster.CommonSlideData!.Background!.BackgroundProperties!
            .GetFirstChild<A.SolidFill>()!.GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);
        Assert.Equal(layoutsBefore, string.Concat(savedMaster.SlideLayoutParts.Select(part => part.SlideLayout.OuterXml)));
        Assert.Equal("123456", savedMaster.ThemePart!.Theme.ThemeElements!.ColorScheme!.Accent1Color!
            .GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);
        Assert.Equal("Second pass", saved.GetTheme().Name);
        Assert.Contains("lnSpc", savedMaster.SlideMaster.TextStyles!.TitleStyle!.OuterXml);
        Assert.Empty(saved.ValidateWithSchema());
    }

    private static DocumentFormat.OpenXml.Presentation.Shape BrandShape(uint id, string name) => new(
        new DocumentFormat.OpenXml.Presentation.NonVisualShapeProperties(
            new DocumentFormat.OpenXml.Presentation.NonVisualDrawingProperties { Id = id, Name = name },
            new DocumentFormat.OpenXml.Presentation.NonVisualShapeDrawingProperties(),
            new DocumentFormat.OpenXml.Presentation.ApplicationNonVisualDrawingProperties()),
        new DocumentFormat.OpenXml.Presentation.ShapeProperties());
}
