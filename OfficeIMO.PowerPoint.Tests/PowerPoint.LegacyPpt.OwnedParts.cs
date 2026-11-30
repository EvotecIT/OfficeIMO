using System.IO.Compression;
using System.Xml;
using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml.VariantTypes;
using OfficeIMO.Core.Internal.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using Xunit;

namespace OfficeIMO.Tests;

public partial class PowerPointLegacyPptTests {
    [Fact]
    public void NativeWriter_ReportsAnExtendedChartAsATypedPackagePart() {
        using PowerPointDocument document = PowerPointDocument.Create();
        PowerPointSlide slide = document.AddSlide();
        ExtendedChartPart chart = slide.SlidePart.AddNewPart<ExtendedChartPart>();
        Feed(chart, "<cx:chartSpace xmlns:cx='http://schemas.microsoft.com/office/drawing/2014/chartex' />");

        LegacyPptWritePreflightReport report = document.AnalyzeLegacyPptWrite();

        Assert.Contains(report.Findings, finding => finding.Code == "ppt-write-package-part");
        Assert.DoesNotContain(report.Findings, finding => finding.Code == "ppt-write-extended-part");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeWriter_DoesNotParseOpaquePayloadsWithDrawingContentTypes(bool embeddedPackage) {
        const string drawingType = "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml";
        using PowerPointDocument document = PowerPointDocument.Create();
        SlidePart slide = document.AddSlide().SlidePart;
        OpenXmlPart payload = embeddedPackage ? slide.AddEmbeddedPackagePart(drawingType) : slide.AddExtendedPart(
            OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "exampleExtension", drawingType, "xml");
        Feed(payload, "<opaque");

        LegacyPptWritePreflightReport report = document.AnalyzeLegacyPptWrite();

        Assert.Contains(report.Findings, finding =>
            finding.Code == (embeddedPackage ? "ppt-write-embedded-package" : "ppt-write-extended-part"));
    }

    [Fact]
    public void NativeWriter_ValidatesWorksheetCommentsBelowSmartArtData() {
        using PowerPointDocument document = PowerPointDocument.Create();
        var diagram = document.AddSlide().SlidePart.AddNewPart<DiagramDataPart>();
        Feed(diagram, "<dataModel xmlns='http://schemas.openxmlformats.org/drawingml/2006/diagram' />");
        var worksheet = diagram.AddNewPart<WorksheetPart>();
        Feed(worksheet, "<worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main' />");
        // Add the worksheet-only descendant directly to the package. The SDK's presentation
        // part factory cannot create a worksheet comments part.
        const string commentsName = "/ppt/worksheet-comments.xml";
        using var package = OfficeOpcEditablePackage.Open(new MemoryStream(document.ToBytes(), writable: false));
        package.CreateXmlPart(commentsName, "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",
            OfficeXmlNamespaces.SpreadsheetML, "notes");
        package.AddRelationship(worksheet.Uri.OriginalString, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments", commentsName);
        using var output = new MemoryStream();
        package.Save(output);
        using LegacyPptPackageView view = LegacyPptPackageView.Open(output.ToArray());

        XmlException error = Assert.Throws<XmlException>(() => LegacyPptWritePreflight.Analyze(view, document));

        Assert.Contains(commentsName, error.Message);
    }

    [Fact]
    public void PackageFingerprint_StopsAtThePackageGraphDepthLimit() {
        using PowerPointDocument document = PowerPointDocument.Create();
        document.AddSlide();
        string owner = document.OpenXmlDocument.PresentationPart!.Uri.OriginalString;
        using var package = OfficeOpcEditablePackage.Open(new MemoryStream(document.ToBytes(), writable: false));
        for (int index = 0; index < 256; index++) {
            string target = "/ppt/catalog/record" + index + ".bin";
            package.CreateBinaryPart(target, "application/octet-stream", new byte[] { 1 });
            package.AddRelationship(owner, "urn:example:catalog-record", target);
            owner = target;
        }
        using var output = new MemoryStream();
        package.Save(output);
        using LegacyPptPackageView view = LegacyPptPackageView.Open(output.ToArray());

        IOException error = Assert.Throws<IOException>(() => LegacyPptPackageFingerprint.Create(view));

        Assert.Contains("part depth", error.Message);
    }

    [Fact]
    public void PackageFingerprint_ValidatesATypedPartThatAlsoHasAnOpaqueAlias() {
        byte[] package;
        string slideName;
        string chartName;
        using (PowerPointDocument document = PowerPointDocument.Create()) {
            PowerPointSlide slide = document.AddSlide();
            slideName = slide.SlidePart.Uri.OriginalString;
            ExtendedChartPart chart = slide.SlidePart.AddNewPart<ExtendedChartPart>();
            chartName = chart.Uri.OriginalString;
            Feed(chart, "<chartSpace xmlns='urn:example:wrong-root' />");
            package = document.ToBytes();
        }
        using var editable = OfficeOpcEditablePackage.Open(new MemoryStream(package, writable: false));
        editable.AddRelationship(slideName, "urn:example:opaque-alias", chartName);
        using var output = new MemoryStream();
        editable.Save(output);
        using LegacyPptPackageView view = LegacyPptPackageView.Open(output.ToArray());

        Assert.Throws<XmlException>(() => LegacyPptPackageFingerprint.Create(view));
    }

    [Fact]
    public void NativeWriter_SeesUnsavedReadOnlyCustomPropertyEdits() {
        byte[] package;
        using (PowerPointDocument original = PowerPointDocument.Create()) {
            original.AddSlide();
            var property = new CustomDocumentProperty(new VTLPWSTR("Ready")) {
                Name = "Status",
                PropertyId = 2,
                FormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
            };
            original.OpenXmlDocument.AddCustomFilePropertiesPart().Properties = new Properties(property);
            package = original.ToBytes();
        }

        using var input = new MemoryStream(package, writable: false);
        using PowerPointDocument document = PowerPointDocument.Load(input, new PowerPointLoadOptions {
            AccessMode = DocumentAccessMode.ReadOnly
        });
        CustomDocumentProperty edited = Assert.Single(document.OpenXmlDocument.CustomFilePropertiesPart!.Properties!
            .Elements<CustomDocumentProperty>());
        edited.RemoveAllChildren();
        edited.AppendChild(new VTNull());

        Assert.Contains(document.AnalyzeLegacyPptWrite().Findings, finding => finding.Code == "ppt-write-document-property");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PackageCapture_ProcessesTypedChildrenBelowAnExtendedChart(bool chartDrawing) {
        byte[] package;
        string childName;
        string childElement = chartDrawing ? "relSizeAnchor" : "clrScheme";
        int childNamespace = chartDrawing ? OfficeXmlNamespaces.ChartDrawing : OfficeXmlNamespaces.DrawingML;
        using (PowerPointDocument source = PowerPointDocument.Create()) {
            ExtendedChartPart chart = source.AddSlide().SlidePart.AddNewPart<ExtendedChartPart>();
            Feed(chart, "<cx:chartSpace xmlns:cx='http://schemas.microsoft.com/office/drawing/2014/chartex' />");
            OpenXmlPart child = chartDrawing ? chart.AddNewPart<ChartDrawingPart>() : chart.AddNewPart<ThemeOverridePart>();
            childName = child.Uri.OriginalString;
            string root = chartDrawing ? "c:userShapes" : "a:themeOverride";
            string fallback = chartDrawing ? "cdr:relSizeAnchor" : "a:clrScheme";
            Feed(child, "<" + root + " xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' " +
                "xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart' " +
                "xmlns:cdr='http://schemas.openxmlformats.org/drawingml/2006/chartDrawing' " +
                "xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006' xmlns:x='urn:example:choice'>" +
                "<mc:AlternateContent><mc:Choice Requires='x'/><mc:Fallback><" + fallback + "/>" +
                "</mc:Fallback></mc:AlternateContent></" + root + ">");
            package = source.ToBytes();
        }

        using var input = new MemoryStream(package, writable: false);
        using PowerPointDocument document = PowerPointDocument.Load(input, new PowerPointLoadOptions {
            OpenSettings = LoadedPartsCompatibility
        });
        using LegacyPptPackageView snapshot = LegacyPptPackageView.Capture(document);

        Assert.False(snapshot.Part(childName).Root.Child(childNamespace, childElement).IsNone);
        Assert.Contains(document.AnalyzeLegacyPptWrite().Findings, finding => finding.Code == "ppt-write-package-part");
        Assert.False(document.IsSdkLoaded);
    }

    [Fact]
    public void CompatibilitySourceLookupLeavesUnrelatedMarkupUnread() {
        byte[] package;
        using (PowerPointDocument source = PowerPointDocument.Create()) {
            source.AddSlide();
            var properties = source.OpenXmlDocument.PresentationPart!.PresentationPropertiesPart!;
            Feed(properties, "<p:presentationPr xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main' " +
                "xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006' xmlns:x='urn:example:unknown' " +
                "mc:MustUnderstand='x' />");
            package = source.ToBytes();
        }

        using var input = new MemoryStream(package);
        using PowerPointDocument document = PowerPointDocument.Load(input, new PowerPointLoadOptions {
            OpenSettings = LoadedPartsCompatibility
        });

        Assert.False(document.TryGetCompatibilitySourcePayload(out var payload, out string? error));
        Assert.Null(payload);
        Assert.Null(error);
        Assert.False(document.IsSdkLoaded);
    }

    [Theory]
    [InlineData(DocumentAccessMode.ReadWrite, OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly)]
    [InlineData(DocumentAccessMode.ReadOnly, OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts)]
    public void NativeWriter_PreflightLeavesSourceCompatibilityMarkupInLaterPptxSave(DocumentAccessMode access,
        OfficeOpenXmlMarkupCompatibilityMode mode) {
        byte[] package;
        using (PowerPointDocument source = PowerPointDocument.Create()) {
            source.AddSlide();
            PresentationPropertiesPart properties = source.OpenXmlDocument.PresentationPart!.PresentationPropertiesPart!;
            Feed(properties, "<p:presentationPr xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main' " +
                "xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006' xmlns:x='urn:example:choice'>" +
                "<mc:AlternateContent><mc:Choice Requires='x'/><mc:Fallback><p:showPr/></mc:Fallback>" +
                "</mc:AlternateContent></p:presentationPr>");
            package = source.ToBytes();
        }

        using var input = new MemoryStream(package);
        OfficeOpenXmlLoadSettings settings = LoadedPartsCompatibility;
        settings.MarkupCompatibilityMode = mode;
        using PowerPointDocument document = PowerPointDocument.Load(input, new PowerPointLoadOptions {
            AccessMode = access,
            OpenSettings = settings
        });
        document.AnalyzeLegacyPptWrite();
        using var pptx = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
        using var propertiesXml = new StreamReader(pptx.GetEntry("ppt/presProps.xml")!.Open());

        Assert.Contains("AlternateContent", propertiesXml.ReadToEnd(), StringComparison.Ordinal);
        Assert.False(document.IsSdkLoaded);
    }

    [Theory]
    [InlineData(OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly, OfficeOpenXmlFileFormatVersion.Office2007, "0")]
    [InlineData(OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly, OfficeOpenXmlFileFormatVersion.Office2016, "1")]
    [InlineData(OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts, OfficeOpenXmlFileFormatVersion.Office2016, "1")]
    public void PackageCapture_SelectsTheTargetBranchOutsideExtensionLists(OfficeOpenXmlMarkupCompatibilityMode mode,
        OfficeOpenXmlFileFormatVersion target, string expected) {
        byte[] fixture;
        using (PowerPointDocument source = PowerPointDocument.Create()) {
            source.AddSlide();
            Feed(source.OpenXmlDocument.PresentationPart!.PresentationPropertiesPart!,
                "<p:presentationPr xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main' " +
                "xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006' xmlns:x='urn:example:unknown'>" +
                "<mc:AlternateContent><mc:Choice Requires='p14' xmlns:p14='http://schemas.microsoft.com/office/powerpoint/2010/main'>" +
                "<mc:AlternateContent><mc:Choice Requires='p14'><p:showPr loop='1'/></mc:Choice>" +
                "<mc:Fallback><p:showPr loop='0'/></mc:Fallback></mc:AlternateContent></mc:Choice>" +
                "<mc:Fallback><p:showPr loop='0'/></mc:Fallback></mc:AlternateContent>" +
                "<p:extLst><p:ext uri='{60983464-6333-431E-8DED-0FC2DD260579}'><x:payload>" +
                "<p:showPr loop='2'/><mc:AlternateContent><mc:Choice Requires='x'/><mc:Fallback><p:showPr loop='3'/>" +
                "</mc:Fallback></mc:AlternateContent></x:payload></p:ext></p:extLst></p:presentationPr>");
            fixture = source.ToBytes();
        }

        OfficeOpenXmlLoadSettings settings = LoadedPartsCompatibility;
        settings.MarkupCompatibilityMode = mode;
        settings.MarkupCompatibilityTargetVersion = target;
        using PowerPointDocument document = PowerPointDocument.Load(new MemoryStream(fixture),
            new PowerPointLoadOptions { OpenSettings = settings });
        using LegacyPptPackageView snapshot = LegacyPptPackageView.Capture(document);
        var root = snapshot.Part("/ppt/presProps.xml").Root;
        const int p = OfficeXmlNamespaces.PresentationML;
        var show = root.Child(p, "showPr");
        Assert.Equal(expected, show.Attribute("loop"));
        Assert.True(show.NextSiblingNamed(p, "showPr").IsNone);
        var payload = root.Child(p, "extLst").Child(p, "ext").FirstChild;
        Assert.Equal("2", payload.Child(p, "showPr").Attribute("loop"));
        Assert.False(payload.Child(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent").IsNone);
        Assert.False(document.IsSdkLoaded);
    }

    private static OfficeOpenXmlLoadSettings LoadedPartsCompatibility => new() {
        MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly,
        MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2016
    };

    [Fact]
    public void NativeWriter_RejectsPresentationPropertiesWithTheWrongRootNamespace() {
        using PowerPointDocument document = PowerPointDocument.Create();
        document.AddSlide();
        PresentationPropertiesPart properties = document.OpenXmlDocument.PresentationPart!.PresentationPropertiesPart!;
        Feed(properties, "<presentationPr xmlns='urn:example:unrelated' />");

        Assert.Throws<XmlException>(() => document.AnalyzeLegacyPptWrite());
    }

    [Fact]
    public void PackageFingerprint_IsStableWhenAnOpaquePartIsRecompressed() {
        byte[] package;
        using (PowerPointDocument document = PowerPointDocument.Create()) {
            document.AddSlide();
            CustomXmlPart part = document.OpenXmlDocument.PresentationPart!.AddCustomXmlPart(CustomXmlPartType.CustomXml);
            Feed(part, "<part>" + new string('x', 1024) + "</part>");
            package = document.ToBytes();
        }
        using LegacyPptPackageView stored = LegacyPptPackageView.Open(Repack(CompressionLevel.NoCompression));
        using LegacyPptPackageView deflated = LegacyPptPackageView.Open(Repack(CompressionLevel.Optimal));

        Assert.Equal(LegacyPptPackageFingerprint.Create(stored), LegacyPptPackageFingerprint.Create(deflated));

        byte[] Repack(CompressionLevel level) {
            using var input = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
            using var buffer = new MemoryStream();
            using (var output = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true)) {
                foreach (ZipArchiveEntry part in input.Entries) {
                    using Stream source = part.Open();
                    using Stream target = output.CreateEntry(part.FullName, level).Open();
                    source.CopyTo(target);
                }
            }
            return buffer.ToArray();
        }
    }

    [Theory]
    [InlineData("<part><!-- first --></part>", "<part><!-- second --></part>")]
    [InlineData("<part", "<other")]
    public void PackageFingerprint_DistinguishesOpaqueCustomXmlBytes(string first, string second) {
        using PowerPointDocument document = PowerPointDocument.Create();
        document.AddSlide();
        CustomXmlPart part = document.OpenXmlDocument.PresentationPart!.AddCustomXmlPart(CustomXmlPartType.CustomXml);
        Feed(part, first);
        using LegacyPptPackageView original = LegacyPptPackageView.Open(document.CapturePackageBytes());
        Feed(part, second);
        using LegacyPptPackageView changed = LegacyPptPackageView.Open(document.CapturePackageBytes());

        Assert.NotEqual(LegacyPptPackageFingerprint.Create(original), LegacyPptPackageFingerprint.Create(changed));
    }

    [Theory]
    [InlineData("<x:container xmlns:x='urn:example:extension'><a:pPr><a:buBlip /></a:pPr></x:container>")]
    [InlineData("<p:unknown><p:txBody><a:p><a:pPr><a:buBlip /></a:pPr></a:p></p:txBody></p:unknown>")]
    [InlineData("<mc:AlternateContent><mc:Choice Requires='a'><a:pPr><a:buBlip /></a:pPr></mc:Choice><mc:Fallback /></mc:AlternateContent>")]
    public void NativeWriter_IgnoresPictureBulletsOutsideTypedMarkup(string extension) {
        using PowerPointDocument document = PowerPointDocument.Create();
        document.AddSlide();
        PresentationPropertiesPart properties = document.OpenXmlDocument.PresentationPart!.PresentationPropertiesPart!;
        Feed(properties, "<p:presentationPr xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main' " +
            "xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' " +
            "xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'>" + extension + "</p:presentationPr>");

        LegacyPptWritePreflightReport report = document.AnalyzeLegacyPptWrite();

        Assert.DoesNotContain(report.Findings, finding => finding.Code == "ppt-write-picture-bullet");
    }
}
