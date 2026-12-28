using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests;

internal static class PowerPointPackageFixture {
    /// <summary>What exports draw for the outline of a shape at the given size.</summary>
    internal static OfficeIMO.Drawing.OfficeDrawing DrawShape(PowerPointShape shape, double width, double height, List<OfficeDiagnostic> diagnostics) =>
        PowerPointSlideImageRenderer.CreateShapeDrawing(shape, width, height,
            PowerPointSlideImageRenderer.CreatePaintContext(shape, 0D, 0D, diagnostics, _ => null, default), out _)!;

    internal static void WriteBytes(Stream stream, byte[] bytes) => stream.Write(bytes, 0, bytes.Length);

    internal static PresentationDocument Open(PowerPointDocument document) =>
        Open(document.CapturePackageBytes());

    internal static PresentationDocument Open(byte[] package) =>
        PresentationDocument.Open(new MemoryStream(package, writable: false), false);

    internal static IReadOnlyList<ValidationErrorInfo> Validate(PowerPointDocument document) {
        using var package = Open(document);
        return new OpenXmlValidator().Validate(package).ToList();
    }

    internal static PresentationDocumentType DocumentType(PowerPointDocument document) {
        using var package = Open(document);
        return package.DocumentType;
    }

    internal static int DataPartCount(PowerPointDocument document) {
        using var package = Open(document);
        return package.DataParts.Count();
    }

    internal static byte[] Edit(PowerPointDocument document, Action<PresentationDocument> edit) {
        using var stream = new MemoryStream();
        WriteBytes(stream, document.ToBytes());
        stream.Position = 0;
        using (var package = PresentationDocument.Open(stream, true)) {
            edit(package);
        }
        return stream.ToArray();
    }

    internal static PowerPointDocument LoadEdited(PowerPointDocument document, Action<PresentationDocument> edit) =>
        PowerPointDocument.Load(new MemoryStream(Edit(document, edit)));

    internal static SlidePart FindSlidePart(PresentationDocument package, PowerPointSlide slide) =>
        package.PresentationPart!.SlideParts.Single(part => part.Uri.OriginalString == slide.PartRef.Name);

    internal static void Inspect(PowerPointDocument document, Action<PresentationDocument> verify) {
        using var package = Open(document);
        verify(package);
    }

    internal static void InspectSlide(PowerPointSlide slide, Action<SlidePart> verify) =>
        Inspect(slide.OwnerDocument, package => verify(FindSlidePart(package, slide)));

    internal static void AppendShapeAction(PowerPointShape shape, OpenXmlElement action) {
        shape.NonVisualDrawingElement(create: false).Append(ReadNode(action));
        shape.OwnerPartRef.MarkEdited();
    }

    internal static string AddAudio(PowerPointSlide slide, byte[] bytes,
        string contentType = "audio/wav", string extension = ".wav") {
        OfficeOpcEditablePackage package = slide.OwnerDocument.EditablePackage!;
        int number = 1;
        string name;
        do {
            name = "/ppt/media/fixture-sound" + number++ + extension;
        } while (package.PartExists(name));
        package.CreateBinaryPart(name, contentType, bytes);
        return package.AddRelationship(slide.PartRef.Name, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio", name);
    }

    internal const string ClassicCommentsType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments";
    internal const string ClassicAuthorsType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "commentAuthors";
    internal const string ModernAuthorsType = "http://schemas.microsoft.com/office/2018/10/relationships/authors";

    internal static PowerPointPartRef ClassicComments(PowerPointSlide slide) => slide.PartRef.RelatedPart(ClassicCommentsType);

    internal static PowerPointPartRef ClassicAuthors(PowerPointDocument document) =>
        document.PresentationPartRef.RelatedPart(ClassicAuthorsType);

    internal static PowerPointPartRef ModernComments(PowerPointSlide slide) =>
        slide.PartRef.RelatedPart(PowerPointDocument.ModernReviewCommentsRelationship);

    internal static PowerPointPartRef ModernAuthors(PowerPointDocument document) =>
        document.PresentationPartRef.RelatedPart(ModernAuthorsType);

    internal static PowerPointPartRef LayoutPart(PowerPointSlide slide) =>
        slide.PartRef.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType);

    internal static PowerPointPartRef MasterPart(PowerPointPartRef layout) =>
        layout.RelatedPart(PowerPointPartRef.SlideMasterRelationshipType);

    internal static OfficeXmlNode ShapeTree(PowerPointPartRef part) {
        const int p = OfficeXmlNamespaces.PresentationML;
        return part.Root.Child(p, "cSld").Child(p, "spTree");
    }

    internal static void AppendShape(PowerPointPartRef owner, OpenXmlElement shape) {
        OfficeXmlNode tree = ShapeTree(owner);
        tree.InsertBefore(ReadNode(shape), tree.Child(OfficeXmlNamespaces.PresentationML, "extLst"));
        owner.MarkEdited();
    }

    internal static void MoveShapeToPart(PowerPointShape shape, PowerPointPartRef owner) {
        OfficeXmlNode tree = ShapeTree(owner);
        tree.InsertBefore(shape.XmlElement.Clone(), tree.Child(OfficeXmlNamespaces.PresentationML, "extLst"));
        shape.XmlElement.Remove();
        shape.OwnerPartRef.MarkEdited();
        owner.MarkEdited();
    }

    internal static string AddFixtureImage(PowerPointPartRef owner, byte[] bytes) {
        OfficeOpcEditablePackage package = owner.Document!.EditablePackage!;
        const string imageType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image";
        int number = 1;
        string name;
        do {
            name = "/ppt/media/fixture-image" + number++ + ".png";
        } while (package.PartExists(name));
        package.CreateBinaryPart(name, "image/png", bytes);
        string id = package.AddRelationship(owner.Name, imageType, name);
        owner.Document!.InvalidatePackageRelationships();
        owner.MarkEdited();
        return id;
    }

    internal static A.ThemeElements ReadMasterTheme(PowerPointSlide slide) {
        PowerPointPartRef theme = MasterPart(LayoutPart(slide)).RelatedPart(PowerPointPartRef.ThemeRelationshipType);
        return new A.ThemeElements(Encoding.UTF8.GetString(theme.Root.Child(OfficeXmlNamespaces.DrawingML, "themeElements").OuterXml()));
    }

    internal static A.ThemeOverride ReadThemeOverride(PowerPointPartRef owner) =>
        new(Encoding.UTF8.GetString(owner.RelatedPart(PowerPointPartRef.ThemeOverrideRelationshipType).Root.OuterXml()));

    internal static void AddThemeOverride(PowerPointPartRef owner, A.ThemeOverride markup) {
        string name = "/ppt/theme/fixture-override-" + Path.GetFileNameWithoutExtension(owner.Name) + ".xml";
        const string contentType = "application/vnd.openxmlformats-officedocument.themeOverride+xml";
        OfficeOpcEditablePackage package = owner.Document!.EditablePackage!;
        package.CreateBinaryPart(name, contentType, Encoding.UTF8.GetBytes(markup.OuterXml));
        package.AddRelationship(owner.Name, PowerPointPartRef.ThemeOverrideRelationshipType, name);
        owner.Document!.InvalidatePackageRelationships();
        owner.MarkEdited();
    }

    internal static A.FormatScheme ReadFormatScheme(PowerPointSlide slide) =>
        new(Encoding.UTF8.GetString(PowerPointThemeScope.For(slide.PartRef).FormatScheme.OuterXml()));

    internal static void WriteFormatScheme(PowerPointSlide slide, A.FormatScheme markup) {
        const int a = OfficeXmlNamespaces.DrawingML;
        PowerPointPartRef theme = PowerPointPackageFixture.MasterPart(PowerPointPackageFixture.LayoutPart(slide))
            .RelatedPart(PowerPointPartRef.ThemeRelationshipType);
        OfficeXmlNode elements = theme.Root.Child(a, "themeElements");
        OfficeXmlNode existing = elements.Child(a, "fmtScheme");
        elements.InsertBefore(PowerPointPackageFixture.ReadNode(markup), existing);
        existing.Remove();
        theme.MarkEdited();
    }

    internal static P.Shape ReadShapeMarkup(PowerPointShape shape) =>
        new(Encoding.UTF8.GetString(shape.XmlElement.OuterXml()));

    internal static P.Picture ReadPictureMarkup(PowerPointImage picture) =>
        new(Encoding.UTF8.GetString(picture.XmlElement.OuterXml()));

    internal static void SetTextBody(PowerPointTextBox box, P.TextBody body) {
        OfficeXmlNode previous = box.BodyElement;
        box.XmlElement.InsertBefore(ReadNode(body), previous);
        previous.Remove();
        box.OwnerPartRef.MarkEdited();
    }

    internal static void WriteShapeMarkup(PowerPointShape shape, OpenXmlElement markup) {
        OfficeXmlNode root = shape.XmlElement;
        while (root.FirstChild.Exists) root.FirstChild.Remove();
        foreach (OpenXmlElement child in markup.ChildElements)
            root.Append(ReadNode(child));
        shape.OwnerPartRef.MarkEdited();
    }

    internal static void SetBackground(PowerPointPartRef part, P.Background background) {
        const int p = OfficeXmlNamespaces.PresentationML;
        OfficeXmlNode slideData = part.Root.Child(p, "cSld");
        slideData.Child(p, "bg").Remove();
        slideData.InsertOrdered(ReadNode(background), PCommonSlideDataView.Order);
        part.MarkEdited();
    }

    internal static P.Slide ReadSlideMarkup(PowerPointSlide slide) =>
        new(Encoding.UTF8.GetString(slide.PartRef.Root.OuterXml()));

    internal static void SetSlideChild(PowerPointSlide slide, string localName, OpenXmlElement? markup) {
        const int presentation = OfficeXmlNamespaces.PresentationML;
        OfficeXmlNode root = slide.PartRef.Root;
        OfficeXmlNode existing = root.Child(presentation, localName);
        if (markup != null) {
            if (existing.IsNone) existing = root.AddOrdered(presentation, localName, PSlideView.Order);
            root.InsertBefore(ReadNode(markup), existing);
        }
        existing.Remove();
        slide.PartRef.MarkEdited();
    }

    internal static OfficeXmlNode ReadNode(OpenXmlElement? markup) {
        if (markup == null) return default;
        byte[] bytes = Encoding.UTF8.GetBytes(markup.OuterXml);
        OfficeXmlTree tree = OfficeXmlTree.Parse(bytes, bytes.Length, new OfficeXmlNamespaces.Table());
        return new OfficeXmlNode(tree, tree.Root);
    }

    internal static C.ChartSpace ReadChartSpace(PowerPointChart chart) =>
        new(Encoding.UTF8.GetString(chart.ChartSpaceNode.OuterXml()));

    internal static void EditChartSpace(PowerPointChart chart, Action<C.ChartSpace> edit) {
        C.ChartSpace markup = ReadChartSpace(chart);
        edit(markup);
        WriteChartSpace(chart, markup);
    }

    internal static void WriteChartSpace(PowerPointChart chart, C.ChartSpace markup) =>
        chart.ChartPartRef.ReplaceBytes(Encoding.UTF8.GetBytes(markup.OuterXml));

    internal static void EditChartWorkbook(PowerPointChart chart, Action<SpreadsheetDocument> edit) {
        PowerPointPartRef part = chart.ChartPartRef.RelatedPart(PowerPointChartPart.PackageRelationshipType);
        using var bytes = new MemoryStream();
        WriteBytes(bytes, part.ReadBytes());
        bytes.Position = 0;
        using (var workbook = SpreadsheetDocument.Open(bytes, true)) {
            edit(workbook);
        }
        part.ReplaceBytes(bytes.ToArray());
    }

    internal static void RemoveChartStyles(PowerPointChart chart) {
        PowerPointPartRef owner = chart.ChartPartRef;
        const string type = PowerPointChartPart.ChartStyleRelationshipType;
        foreach (PowerPointPartRef style in owner.RelatedParts(type).ToArray()) {
            owner.RemoveRelationshipIfUnused(owner.RelationshipIdOf(style, type)!, default, deleteDetachedGraph: true);
        }
    }

    internal static IReadOnlyList<ValidationErrorInfo> ValidateChart(PowerPointChart chart) {
        using var package = Open(chart.OwnerPartRef.Document!);
        string path = chart.ChartPartRef.Name;
        ChartPart part = package.PresentationPart!.SlideParts.SelectMany(slide => slide.ChartParts)
            .Single(chartPart => chartPart.Uri.OriginalString == path);
        return new OpenXmlValidator().Validate(part).ToList();
    }
}
