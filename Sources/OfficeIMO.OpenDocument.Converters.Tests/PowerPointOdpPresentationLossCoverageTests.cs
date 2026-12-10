using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using A = DocumentFormat.OpenXml.Drawing;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class PowerPointOdpPresentationLossCoverageTests {
    [Fact]
    public void ReportsTimingLossFromSelectedTransitionFallbacks() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "TransitionsThemes.pptx");
        using PowerPointDocument source = PowerPointDocument.Load(path, new PowerPointLoadOptions {
            AccessMode = DocumentAccessMode.ReadOnly,
            PackageOptions = new OfficeOpenXmlPackageOptions {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly,
                MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2007
            }
        });

        OdfConversionResult<OdpPresentation> conversion = source.ConvertToOpenDocumentWithEvidence();
        OdfConversionMapping timing = Assert.Single(conversion.Report.Mappings, mapping => mapping.Feature == "slide-transition-timing");
        Assert.Equal(OdfConversionMappingStatus.Unsupported, timing.Status);
        Assert.Equal(9, timing.Count);

        OdpPresentation reopened = OdpPresentation.Load(new MemoryStream(conversion.Value.ToBytes()));
        Assert.Equal(source.Slides.Count, reopened.Slides.Count);
        Assert.Equal("fade", reopened.Slides[10].TransitionStyle);
    }

    [Fact]
    public void PicturePlaceholderIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        byte[] png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        using var image = new MemoryStream(png, writable: false);
        source.Slides[0].AddImage(image, OfficeImageFormat.Png);
        using var fixture = new PowerPointPptxFixture(source);
        Picture picture = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<Picture>().Single();
        picture.NonVisualPictureProperties!.ApplicationNonVisualDrawingProperties!
            .Append(new PlaceholderShape { Type = PlaceholderValues.Picture });

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "placeholder-roles");
    }

    [Fact]
    public void NonTextShapePlaceholderIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(50));
        using var fixture = new PowerPointPptxFixture(source);
        Shape shape = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<Shape>().Single();
        shape.TextBody?.Remove();
        shape.NonVisualShapeProperties!.ApplicationNonVisualDrawingProperties!
            .Append(new PlaceholderShape { Type = PlaceholderValues.Object });

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "placeholder-roles");
    }

    [Fact]
    public void TextPlaceholderIndexAndOrientationAreExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].AddTextBox("Agenda",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(50));
        using var fixture = new PowerPointPptxFixture(source);
        Shape shape = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<Shape>().Single();
        PlaceholderShape placeholder = shape.NonVisualShapeProperties!
            .ApplicationNonVisualDrawingProperties!.GetFirstChild<PlaceholderShape>()
            ?? shape.NonVisualShapeProperties.ApplicationNonVisualDrawingProperties
                .AppendChild(new PlaceholderShape { Type = PlaceholderValues.Body });
        placeholder.Index = 7U;
        placeholder.Orientation = DirectionValues.Vertical;

        Assert.NotNull(shape.TextBody);
        Assert.Equal(7U, shape.NonVisualShapeProperties.ApplicationNonVisualDrawingProperties
            .GetFirstChild<PlaceholderShape>()?.Index?.Value);

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "placeholder-metadata");
    }

    [Fact]
    public void ThemeRunColorIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].AddTextBox("Theme",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(50));
        using var fixture = new PowerPointPptxFixture(source);
        A.Run run = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<A.Run>().Single();
        run.RunProperties ??= new A.RunProperties();
        run.RunProperties.Append(new A.SolidFill(new A.SchemeColor {
            Val = A.SchemeColorValues.Accent1 }));

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "text-colors");
    }

    [Fact]
    public void AuthoredThemeAndRunTypographyAreExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].AddTextBox("Spaced",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(50));
        using (var fixture = new PowerPointPptxFixture(source)) {
            A.Run run = fixture.Package.PresentationPart!.SlideParts.First().Slide!.Descendants<A.Run>().Single();
            run.RunProperties ??= new A.RunProperties();
            run.RunProperties.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("", "spc", "", "120"));
            using PowerPointDocument loaded = fixture.Load();
            AssertLoss(loaded, "text-typography");
        }

        using (var fixture = new PowerPointPptxFixture(source)) {
            var theme = fixture.Package.PresentationPart!.SlideMasterParts.First().ThemePart!.Theme!;
            theme.ThemeElements!.ColorScheme!.Descendants<A.RgbColorModelHex>().First().Val = "123456";
            using PowerPointDocument loaded = fixture.Load();
            AssertLoss(loaded, "theme");
        }
    }

    [Fact]
    public void SlideThemeAndColorMapOverridesAreExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        using var fixture = new PowerPointPptxFixture(source);
        SlidePart slide = fixture.Package.PresentationPart!.SlideParts.First();
        ThemeOverridePart theme = slide.AddNewPart<ThemeOverridePart>();
        theme.ThemeOverride = new A.ThemeOverride(new A.ColorScheme { Name = "Authored" });
        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "theme");
    }

    [Fact]
    public void AuthoredColorMapOverrideIsExplicitLossWithoutFlaggingDefaultMarker() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        OdfConversionResult<OdpPresentation> baseline = source.ConvertToOpenDocumentWithEvidence();
        Assert.DoesNotContain(baseline.Report.Mappings, mapping => mapping.Feature == "theme");
        using var fixture = new PowerPointPptxFixture(source);
        SlidePart slide = fixture.Package.PresentationPart!.SlideParts.First();
        slide.Slide!.ColorMapOverride = new ColorMapOverride(new A.OverrideColorMapping {
            Accent1 = A.ColorSchemeIndexValues.Accent2
        });
        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "theme");
    }

    [Fact]
    public void SoundOnlyPowerPointTransitionIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].StopTransitionSound();

        AssertLoss(source, "slide-transition-timing");
    }

    [Fact]
    public void MediaPosterDoesNotHideMediaLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        using var audio = new MemoryStream(new byte[] { 0x52, 0x49, 0x46, 0x46, 0, 0, 0, 0 });
        source.Slides[0].AddAudio(audio, "audio/wav", ".wav");

        AssertLoss(source, "shapes");
    }

    [Fact]
    public void EmbeddedPowerPointFontIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        using var fixture = new PowerPointPptxFixture(source);
        Presentation presentation = fixture.Package.PresentationPart!.Presentation!;
        presentation.Append(new EmbeddedFontList(new EmbeddedFont()));

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "embedded-fonts");
    }

    [Fact]
    public void TransformedDefaultRunColorIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].AddTextBox("Alpha",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(50));
        using var fixture = new PowerPointPptxFixture(source);
        A.Paragraph paragraph = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<A.Paragraph>().Single();
        paragraph.ParagraphProperties ??= new A.ParagraphProperties();
        paragraph.ParagraphProperties.Append(new A.DefaultRunProperties(
            new A.SolidFill(new A.RgbColorModelHex(new A.Alpha { Val = 50000 }) {
                Val = "336699" })));

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "text-colors");
    }

    [Fact]
    public void PlainRgbParagraphDefaultColorIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].AddTextBox("Inherited",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(50));
        using var fixture = new PowerPointPptxFixture(source);
        A.Paragraph paragraph = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<A.Paragraph>().Single();
        paragraph.ParagraphProperties ??= new A.ParagraphProperties();
        paragraph.ParagraphProperties.Append(new A.DefaultRunProperties(
            new A.SolidFill(new A.RgbColorModelHex { Val = "336699" })));

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "text-colors");
    }

    [Fact]
    public void InheritedDefaultRunFormattingIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].AddTextBox("Inherited",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(50));
        using var fixture = new PowerPointPptxFixture(source);
        A.Paragraph paragraph = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<A.Paragraph>().Single();
        paragraph.ParagraphProperties ??= new A.ParagraphProperties();
        paragraph.ParagraphProperties.Append(new A.DefaultRunProperties { Bold = true, FontSize = 1600 });

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "text-typography");
    }

    [Fact]
    public void EmptyParagraphEndRunFormattingIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(50));
        using var fixture = new PowerPointPptxFixture(source);
        A.Paragraph paragraph = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<A.Paragraph>().Single();
        paragraph.Append(new A.EndParagraphRunProperties { FontSize = 1600 });

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "text-typography");
    }

    [Fact]
    public void ThemeHighlightAndSpeakerNoteColorAreExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].AddTextBox("Highlight",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(50));
        using (var fixture = new PowerPointPptxFixture(source)) {
            A.Run run = fixture.Package.PresentationPart!.SlideParts.First().Slide!.Descendants<A.Run>().Single();
            run.RunProperties ??= new A.RunProperties();
            run.RunProperties.Append(new A.Highlight(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }));
            using PowerPointDocument loaded = fixture.Load();
            AssertLoss(loaded, "text-colors");
        }

        source.Slides[0].Notes.Text = "Speaker note";
        using (var fixture = new PowerPointPptxFixture(source)) {
            A.Run noteRun = fixture.Package.PresentationPart!.SlideParts.First()
                .NotesSlidePart!.NotesSlide!.Descendants<A.Run>().Single();
            noteRun.RunProperties ??= new A.RunProperties();
            noteRun.RunProperties.Append(new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }));
            using PowerPointDocument loaded = fixture.Load();
            AssertLoss(loaded, "text-colors");
        }
    }

    [Fact]
    public void AuthoredHandoutMasterIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        using var fixture = new PowerPointPptxFixture(source);
        PresentationPart presentation = fixture.Package.PresentationPart!;
        HandoutMasterPart handout = presentation.HandoutMasterPart ?? presentation.AddNewPart<HandoutMasterPart>();
        CommonSlideData common = (CommonSlideData)presentation.SlideMasterParts.First()
            .SlideMaster!.CommonSlideData!.CloneNode(true);
        common.Background = new Background(new BackgroundProperties(
            new A.SolidFill(new A.RgbColorModelHex { Val = "336699" })));
        handout.HandoutMaster = new HandoutMaster(common);

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "handout-master");
    }

    [Fact]
    public void AuthoredShowPropertiesAreExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        using var fixture = new PowerPointPptxFixture(source);
        PresentationPart presentation = fixture.Package.PresentationPart!;
        PresentationPropertiesPart properties = presentation.PresentationPropertiesPart ??
            presentation.AddNewPart<PresentationPropertiesPart>();
        properties.PresentationProperties = new PresentationProperties(
            new ShowProperties { Loop = true });

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "slide-show-settings");
    }

    [Fact]
    public void PowerPointPrintPropertiesAreExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        using var fixture = new PowerPointPptxFixture(source);
        PresentationPart presentation = fixture.Package.PresentationPart!;
        PresentationPropertiesPart properties = presentation.PresentationPropertiesPart ??
            presentation.AddNewPart<PresentationPropertiesPart>();
        properties.PresentationProperties ??= new PresentationProperties();
        properties.PresentationProperties.Append(new DocumentFormat.OpenXml.OpenXmlUnknownElement(
            "p", "prnPr", "http://schemas.openxmlformats.org/presentationml/2006/main"));

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "presentation-properties");
    }

    [Fact]
    public void PerSlideNotesBackgroundAndMasterVisibilityAreExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].Notes.Text = "Speaker note";
        OdfConversionResult<OdpPresentation> baseline = source.ConvertToOpenDocumentWithEvidence();
        Assert.DoesNotContain(baseline.Report.Mappings, mapping => mapping.Feature == "notes-slide-appearance");

        using (var fixture = new PowerPointPptxFixture(source)) {
            NotesSlide notes = fixture.Package.PresentationPart!.SlideParts.First().NotesSlidePart!.NotesSlide!;
            notes.CommonSlideData!.Background = new Background(new BackgroundProperties(
                new A.SolidFill(new A.RgbColorModelHex { Val = "336699" })));
            using PowerPointDocument painted = fixture.Load();
            AssertLoss(painted, "notes-slide-appearance");
        }

        using (var fixture = new PowerPointPptxFixture(source)) {
            fixture.Package.PresentationPart!.SlideParts.First().NotesSlidePart!.NotesSlide!.ShowMasterShapes = false;
            using PowerPointDocument withoutMaster = fixture.Load();
            AssertLoss(withoutMaster, "notes-slide-appearance");
        }
    }

    [Fact]
    public void SpeakerNoteParagraphLayoutAndTextBodyGeometryAreExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].Notes.Text = "Speaker note";
        using (var fixture = new PowerPointPptxFixture(source)) {
            NotesSlide notes = fixture.Package.PresentationPart!.SlideParts.First().NotesSlidePart!.NotesSlide!;
            A.Paragraph paragraph = notes.Descendants<A.Paragraph>()
                .Single(item => item.InnerText.Contains("Speaker note", StringComparison.Ordinal));
            paragraph.ParagraphProperties = new A.ParagraphProperties { LeftMargin = 914400 };
            using PowerPointDocument indented = fixture.Load();
            AssertLoss(indented, "paragraph-layout");
        }

        using (var fixture = new PowerPointPptxFixture(source)) {
            NotesSlide notes = fixture.Package.PresentationPart!.SlideParts.First().NotesSlidePart!.NotesSlide!;
            A.BodyProperties body = notes.Descendants<Shape>()
                .Select(shape => shape.TextBody?.BodyProperties).First(item => item != null)!;
            body.Rotation = 5400000;
            using PowerPointDocument rotated = fixture.Load();
            AssertLoss(rotated, "notes-slide-appearance");
        }
    }

    [Fact]
    public void SpeakerNoteShapeDescriptionIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].Notes.Text = "Speaker note";
        using var fixture = new PowerPointPptxFixture(source);
        NotesSlide notes = fixture.Package.PresentationPart!.SlideParts.First()
            .NotesSlidePart!.NotesSlide!;
        notes.Descendants<Shape>().First().NonVisualShapeProperties!
            .NonVisualDrawingProperties!.Description = "Presenter context";

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "shape-accessibility");
    }

    [Fact]
    public void SolidSlideBackgroundEffectIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        using var fixture = new PowerPointPptxFixture(source);
        fixture.Package.PresentationPart!.SlideParts.First().Slide!.CommonSlideData!.Background =
            new Background(new BackgroundProperties(new A.SolidFill(new A.RgbColorModelHex {
                Val = "336699" })) { ShadeToTitle = true });

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "slide-backgrounds");
    }

    [Fact]
    public void PowerPointShapeLocksAreExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(50));
        using var fixture = new PowerPointPptxFixture(source);
        Shape shape = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<Shape>().Single();
        NonVisualShapeDrawingProperties drawing = shape.NonVisualShapeProperties!
            .NonVisualShapeDrawingProperties!;
        A.ShapeLocks locks = drawing.GetFirstChild<A.ShapeLocks>() ??
            drawing.AppendChild(new A.ShapeLocks());
        locks.NoMove = true;

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "shape-locks");
    }

    [Fact]
    public void StockPictureAspectLockDoesNotHideAuthoredPictureRestrictions() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        byte[] png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        using var image = new MemoryStream(png, writable: false);
        source.Slides[0].AddImage(image, OfficeImageFormat.Png);
        OdfConversionResult<OdpPresentation> baseline = source.ConvertToOpenDocumentWithEvidence();
        Assert.DoesNotContain(baseline.Report.Mappings, mapping => mapping.Feature == "shape-locks");

        using var fixture = new PowerPointPptxFixture(source);
        Picture picture = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<Picture>().Single();
        A.PictureLocks locks = picture.NonVisualPictureProperties!
            .NonVisualPictureDrawingProperties!.GetFirstChild<A.PictureLocks>()!;
        locks.NoResize = true;
        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "shape-locks");
    }

    [Fact]
    public void NegativePowerPointImageCropIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        byte[] png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        using var image = new MemoryStream(png, writable: false);
        source.Slides[0].AddImage(image, OfficeImageFormat.Png);
        using var fixture = new PowerPointPptxFixture(source);
        Picture picture = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<Picture>().Single();
        picture.BlipFill!.SourceRectangle = new A.SourceRectangle { Left = -1000 };

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "shape-appearance");
    }

    [Fact]
    public void AuthoredViewPropertiesAreExplicitLossWithoutFlaggingStockDefaults() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        OdfConversionResult<OdpPresentation> baseline = source.ConvertToOpenDocumentWithEvidence();
        Assert.DoesNotContain(baseline.Report.Mappings, mapping => mapping.Feature == "view-settings");
        using var fixture = new PowerPointPptxFixture(source);
        fixture.Package.PresentationPart!.ViewPropertiesPart!.ViewProperties!
            .SlideViewProperties!.CommonSlideViewProperties!.SnapToGrid = true;

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "view-settings");
    }

    [Fact]
    public void MasterHeaderFooterBehaviorIsExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        using var fixture = new PowerPointPptxFixture(source);
        fixture.Package.PresentationPart!.SlideMasterParts.First().SlideMaster!
            .Append(new HeaderFooter { DateTime = true });

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "masters-layouts");
    }

    [Fact]
    public void ShapeDescriptionIsExplicitAccessibilityLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(50));
        using var fixture = new PowerPointPptxFixture(source);
        Shape shape = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<Shape>().Single();
        shape.NonVisualShapeProperties!.NonVisualDrawingProperties!.Description = "Forecast chart";

        using PowerPointDocument loaded = fixture.Load();
        AssertLoss(loaded, "shape-accessibility");
    }

    [Fact]
    public void DecorativeShapeIsExplicitAccessibilityLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(50)).Decorative = true;

        AssertLoss(source, "shape-accessibility");
    }

    [Fact]
    public void UnrelatedNonVisualExtensionDoesNotReportAccessibilityLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.Slides[0].AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(50));
        using var fixture = new PowerPointPptxFixture(source);
        Shape shape = fixture.Package.PresentationPart!.SlideParts.First().Slide!
            .Descendants<Shape>().Single();
        shape.NonVisualShapeProperties!.NonVisualDrawingProperties!
            .Append(new A.NonVisualDrawingPropertiesExtensionList());

        using PowerPointDocument loaded = fixture.Load();
        OdfConversionResult<OdpPresentation> conversion = loaded.ConvertToOpenDocumentWithEvidence();
        Assert.DoesNotContain(conversion.Report.Mappings, mapping =>
            mapping.Feature == "shape-accessibility");
    }

    [Fact]
    public void OdpCustomShowIsExplicitLoss() {
        OdpPresentation source = OdpPresentation.Create();
        source.AddSlide("First");
        XDocument content = source.Package.GetXml("content.xml");
        XElement presentation = content.Descendants(OdfNamespaces.Office + "presentation").Single();
        presentation.Add(new XElement(OdfNamespaces.Presentation + "settings",
            new XElement(OdfNamespaces.Presentation + "show",
                new XAttribute(OdfNamespaces.Presentation + "name", "Tour"))));
        source.Package.MarkXmlDirty("content.xml");

        AssertLoss(source, "custom-shows");
    }

    [Fact]
    public void OdpPlaybackSettingsWithoutNamedShowAreExplicitLoss() {
        OdpPresentation source = OdpPresentation.Create();
        source.AddSlide("First");
        XElement presentation = source.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Office + "presentation").Single();
        presentation.Add(new XElement(OdfNamespaces.Presentation + "settings",
            new XAttribute(OdfNamespaces.Presentation + "endless", "true")));
        source.Package.MarkXmlDirty("content.xml");

        AssertLoss(source, "slide-show-settings");
    }

    [Fact]
    public void OdpParagraphMarginsAndCharacterSpacingAreExplicitLoss() {
        OdpPresentation source = OdpPresentation.Create();
        OdpTextBox box = source.AddSlide().AddTextBox(OdfRect.FromCentimeters(1, 1, 5, 2), "Text");
        OdfStyle style = source.Styles.CreateNamed("SpacedParagraph", OdfStyleFamily.Paragraph);
        style.SetProperty(OdfNamespaces.Style + "paragraph-properties", OdfNamespaces.Fo + "margin-left", "1cm");
        style.SetProperty(OdfNamespaces.Style + "text-properties", OdfNamespaces.Fo + "letter-spacing", "0.2cm");
        box.Paragraphs[0].StyleName = style.Name;

        AssertLoss(source, "paragraph-layout");
    }

    [Fact]
    public void OdpInlineCharacterSpacingIsExplicitLoss() {
        OdpPresentation source = OdpPresentation.Create();
        OdpTextBox box = source.AddSlide().AddTextBox(OdfRect.FromCentimeters(1, 1, 5, 2), "");
        OdfStyle style = source.Styles.CreateNamed("SpacedRun", OdfStyleFamily.Text);
        style.SetProperty(OdfNamespaces.Style + "text-properties", OdfNamespaces.Fo + "letter-spacing", "0.1cm");
        box.Paragraphs[0].AddRun("Text").StyleName = style.Name;

        AssertLoss(source, "paragraph-layout");
    }

    [Fact]
    public void OdpTextOutlineAndNumericWeightAreExplicitLoss() {
        OdpPresentation source = OdpPresentation.Create();
        OdpTextBox box = source.AddSlide().AddTextBox(OdfRect.FromCentimeters(1, 1, 5, 2), "Text");
        OdfStyle style = source.Styles.CreateNamed("Outlined", OdfStyleFamily.Paragraph);
        style.SetProperty(OdfNamespaces.Style + "text-properties", OdfNamespaces.Style + "text-outline", "true");
        style.SetProperty(OdfNamespaces.Style + "text-properties", OdfNamespaces.Fo + "font-weight", "700");
        box.Paragraphs[0].StyleName = style.Name;

        AssertLoss(source, "text-effects");
    }

    [Fact]
    public void OdpTableProtectionIsExplicitLoss() {
        OdpPresentation source = OdpPresentation.Create();
        source.AddSlide().AddTable(OdfRect.FromCentimeters(1, 1, 8, 3), 1, 1);
        XElement cell = source.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Table + "table-cell").Single();
        cell.SetAttributeValue(OdfNamespaces.Table + "protected", "true");
        source.Package.MarkXmlDirty("content.xml");

        AssertLoss(source, "table-protection");
    }

    [Fact]
    public void OdpLayerAssignmentAndNavigationOrderAreExplicitLoss() {
        OdpPresentation source = OdpPresentation.Create();
        OdpSlide slide = source.AddSlide();
        slide.AddRectangle(OdfRect.FromCentimeters(1, 1, 4, 2));
        slide.AddGroup().AddTextBox(OdfRect.FromCentimeters(1, 1, 4, 2), "Nested");
        XDocument content = source.Package.GetXml("content.xml");
        content.Descendants(OdfNamespaces.Draw + "rect").Single()
            .SetAttributeValue(OdfNamespaces.Draw + "layer", "hidden");
        content.Descendants(OdfNamespaces.Draw + "g").Single()
            .Descendants(OdfNamespaces.Draw + "frame").Single()
            .SetAttributeValue(OdfNamespaces.Draw + "layer", "hidden");
        content.Descendants(OdfNamespaces.Draw + "page").Single()
            .SetAttributeValue(OdfNamespaces.Draw + "nav-order", "shape2 shape1");
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "shape-layers" &&
            mapping.Count >= 2);
        AssertLoss(source, "shape-layers");
        AssertLoss(source, "navigation-order");
    }

    [Fact]
    public void PowerPointCompanyAndManagerAreExplicitLoss() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        source.ApplicationProperties.Company = "EvotecIT";
        source.ApplicationProperties.Manager = "Editor";

        AssertLoss(source, "document-metadata");
    }

    [Fact]
    public void ConvertingPowerPointWithMissingApplicationPropertiesKeepsItsApplicationNameEmpty() {
        using PowerPointDocument source = CreateBlankPowerPoint();
        using var fixture = new PowerPointPptxFixture(source);
        if (fixture.Package.ExtendedFilePropertiesPart is { } existingPart)
            fixture.Package.DeletePart(existingPart);
        Assert.Null(fixture.Package.ExtendedFilePropertiesPart);

        using PowerPointDocument loaded = fixture.Load();
        _ = loaded.ConvertToOpenDocumentWithEvidence();

        Assert.Empty(loaded.ApplicationProperties.Application);
    }

    [Fact]
    public void OdpBasicShapeTextIsExplicitLoss() {
        OdpPresentation source = OdpPresentation.Create();
        OdpSlide slide = source.AddSlide();
        slide.AddRectangle(OdfRect.FromCentimeters(1, 1, 4, 2));
        slide.AddEllipse(OdfRect.FromCentimeters(1, 4, 4, 2));
        slide.AddLine(OdfLength.Centimeters(1), OdfLength.Centimeters(7),
            OdfLength.Centimeters(5), OdfLength.Centimeters(7));
        XDocument content = source.Package.GetXml("content.xml");
        content.Descendants(OdfNamespaces.Draw + "rect").Single().Add(
            new XElement(OdfNamespaces.Text + "p", "Rectangle label"));
        content.Descendants(OdfNamespaces.Draw + "ellipse").Single().Add(
            new XElement(OdfNamespaces.Text + "p", "Ellipse label"));
        content.Descendants(OdfNamespaces.Draw + "line").Single().Add(
            new XElement(OdfNamespaces.Text + "p", "Line label"));
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "shape-text" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 3);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new PowerPointOpenDocumentConversionOptions { LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss }));
    }

    [Fact]
    public void OdpTypedTableValueIsExplicitLoss() {
        OdpPresentation source = OdpPresentation.Create();
        source.AddSlide().AddTable(OdfRect.FromCentimeters(1, 1, 8, 3), 1, 1);
        XElement cell = source.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Table + "table-cell").Single();
        cell.SetAttributeValue(OdfNamespaces.Office + "value-type", "float");
        cell.SetAttributeValue(OdfNamespaces.Office + "value", "12.5");
        source.Package.MarkXmlDirty("content.xml");

        AssertLoss(source, "table-values");
    }

    [Fact]
    public void OdpDirectShapeGeometryAndPresentationStyleAreExplicitLoss() {
        OdpPresentation source = OdpPresentation.Create();
        source.AddSlide().AddRectangle(OdfRect.FromCentimeters(1, 1, 4, 2));
        XElement element = source.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Draw + "rect").Single();
        element.SetAttributeValue(OdfNamespaces.Draw + "corner-radius", "0.2cm");
        source.Package.MarkXmlDirty("content.xml");
        AssertLoss(source, "shape-appearance");

        element.Attribute(OdfNamespaces.Draw + "corner-radius")!.Remove();
        OdfStyle style = source.Styles.CreateNamed("Presentation1", OdfStyleFamily.Presentation);
        style.SetProperty(OdfNamespaces.Style + "graphic-properties", OdfNamespaces.Draw + "fill", "solid");
        style.SetProperty(OdfNamespaces.Style + "graphic-properties", OdfNamespaces.Draw + "fill-color", "#FF0000");
        element.SetAttributeValue(OdfNamespaces.Presentation + "style-name", style.Name);
        source.Package.MarkXmlDirty("content.xml");
        AssertLoss(source, "shape-appearance");
    }

    [Fact]
    public void OdpTransitionSoundWithoutVisualEffectIsExplicitLoss() {
        OdpPresentation source = OdpPresentation.Create();
        source.AddSlide();
        XElement page = source.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Draw + "page").Single();
        page.Add(new XElement(OdfNamespaces.Presentation + "sound",
            new XAttribute(OdfNamespaces.XLink + "href", "Sounds/transition.wav")));
        source.Package.MarkXmlDirty("content.xml");

        AssertLoss(source, "slide-transitions");
    }

    [Fact]
    public void OdpDefaultParagraphFormattingAndNoteHeadingAreExplicitLoss() {
        OdpPresentation source = OdpPresentation.Create();
        OdpSlide slide = source.AddSlide();
        slide.AddTextBox(OdfRect.FromCentimeters(1, 1, 4, 2)).AddParagraph("Default paragraph");
        slide.GetOrCreateSpeakerNotes().AddParagraph("Ordinary note");
        XElement styles = source.Package.GetXml("styles.xml").Root!
            .Element(OdfNamespaces.Office + "styles")!;
        styles.Add(new XElement(OdfNamespaces.Style + "default-style",
            new XAttribute(OdfNamespaces.Style + "family", "paragraph"),
            new XElement(OdfNamespaces.Style + "paragraph-properties",
                new XAttribute(OdfNamespaces.Fo + "text-align", "center")),
            new XElement(OdfNamespaces.Style + "text-properties",
                new XAttribute(OdfNamespaces.Fo + "font-weight", "bold"))));
        source.Package.MarkXmlDirty("styles.xml");
        AssertLoss(source, "paragraph-layout");
        AssertLoss(source, "text-effects");

        XElement notes = slide.Element.Element(OdfNamespaces.Presentation + "notes")!;
        notes.Descendants(OdfNamespaces.Draw + "text-box").First().Add(
            new XElement(OdfNamespaces.Text + "h", "Heading"));
        source.Package.MarkXmlDirty("content.xml");
        AssertLoss(source, "speaker-notes");
    }

    [Fact]
    public void OdpNormalDefaultTextEmphasisDoesNotReportLoss() {
        OdpPresentation source = OdpPresentation.Create();
        source.AddSlide().AddTextBox(OdfRect.FromCentimeters(1, 1, 4, 2))
            .AddParagraph("Plain text");
        XElement styles = source.Package.GetXml("styles.xml").Root!
            .Element(OdfNamespaces.Office + "styles")!;
        styles.Add(new XElement(OdfNamespaces.Style + "default-style",
            new XAttribute(OdfNamespaces.Style + "family", "paragraph"),
            new XElement(OdfNamespaces.Style + "text-properties",
                new XAttribute(OdfNamespaces.Fo + "font-weight", "normal"),
                new XAttribute(OdfNamespaces.Fo + "font-style", "normal"))));
        source.Package.MarkXmlDirty("styles.xml");

        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.DoesNotContain(conversion.Report.Mappings, mapping =>
            mapping.Feature == "text-effects" && mapping.Status != OdfConversionMappingStatus.Converted);
    }

    private static PowerPointDocument CreateBlankPowerPoint() {
        PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(),
            new PowerPointCreateOptions());
        source.AddSlide(PowerPointSlideLayoutType.Blank);
        return source;
    }

    private static void AssertLoss(PowerPointDocument source, string feature) {
        OdfConversionResult<OdpPresentation> conversion = source.ConvertToOpenDocumentWithEvidence();
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == feature &&
            mapping.Status != OdfConversionMappingStatus.Converted);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOpenDocumentWithEvidence(
            new PowerPointOpenDocumentConversionOptions { LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss }));
    }

    private static void AssertLoss(OdpPresentation source, string feature) {
        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == feature &&
            mapping.Status != OdfConversionMappingStatus.Converted);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToPowerPointWithEvidence(
            new PowerPointOpenDocumentConversionOptions { LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss }));
    }
}
