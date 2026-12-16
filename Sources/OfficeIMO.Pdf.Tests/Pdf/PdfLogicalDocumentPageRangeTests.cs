using OfficeIMO.Pdf.PowerPoint;
using System.Text;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfDocumentReadResultTests {
    [Fact]
    public void LoadPageRanges_BuildsLogicalModelForSelectedSourcePagesInCallerOrder() {
        byte[] pdf = BuildThreePageLogicalPdf();

        PdfDocumentReadResult logical = PdfDocumentReadResult.LoadPageRanges(pdf, new PdfTextLayoutOptions {
            ForceSingleColumn = true
        }, PdfPageRange.ParseMany("3,1-2,3"));

        Assert.Equal(4, logical.PageCount);
        Assert.Equal(new[] { 3, 1, 2, 3 }, logical.Pages.Select(page => page.PageNumber).ToArray());
        Assert.Contains(logical.Pages[0].TextBlocks, block => block.Text.Contains("Third logical page", StringComparison.Ordinal));
        Assert.Contains(logical.Pages[1].TextBlocks, block => block.Text.Contains("First logical page", StringComparison.Ordinal));
        Assert.Contains(logical.Pages[2].TextBlocks, block => block.Text.Contains("Second logical page", StringComparison.Ordinal));
        Assert.Contains(logical.Pages[3].TextBlocks, block => block.Text.Contains("Third logical page", StringComparison.Ordinal));
        Assert.Equal(2, logical.Pages.Count(page => page.PageNumber == 3));
        Assert.True(logical.HasSourcePage(3));
        Assert.Equal(new[] { 3, 3 }, logical.PagesBySourcePageNumber[3].Select(page => page.PageNumber).ToArray());
        Assert.Same(logical.Pages[0], logical.GetPages(3)[0]);
        Assert.Same(logical.Pages[3], logical.GetPages(3)[1]);
        Assert.Equal(2, logical.TextBlocks.Count(block => block.PageNumber == 3 && block.Text.Contains("Third logical page", StringComparison.Ordinal)));
        Assert.Equal(2, logical.GetElements(3).OfType<PdfLogicalTextBlock>().Count(block => block.Text.Contains("Third logical page", StringComparison.Ordinal)));

        PdfReadDocument document = PdfReadDocument.Open(pdf);
        PdfDocumentReadResult fromDocument = PdfDocumentReadResult.FromPageRanges(document, PdfPageRange.From(2, 2));

        PdfLogicalPage selected = Assert.Single(fromDocument.Pages);
        Assert.Equal(2, selected.PageNumber);
        Assert.Contains(selected.TextBlocks, block => block.Text.Contains("Second logical page", StringComparison.Ordinal));
    }

    [Fact]
    public void LoadPageRanges_FiltersAcroFormFieldsToSelectedSourcePages() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                }
            })
            .TextField("First.Page", width: global::OfficeIMO.OfficeLength.Points(120), height: global::OfficeIMO.OfficeLength.Points(20), value: "one")
            .PageBreak()
            .TextField("Second.Page", width: global::OfficeIMO.OfficeLength.Points(120), height: global::OfficeIMO.OfficeLength.Points(20), value: "two")
            .PageBreak()
            .TextField("Third.Page", width: global::OfficeIMO.OfficeLength.Points(120), height: global::OfficeIMO.OfficeLength.Points(20), value: "three")
            .ToBytes();

        PdfDocumentReadResult logical = PdfDocumentReadResult.LoadPageRanges(pdf, PdfPageRange.ParseMany("2,1,2"));

        Assert.Equal(new[] { 2, 1, 2 }, logical.Pages.Select(page => page.PageNumber).ToArray());
        Assert.Equal(2, logical.Catalog.FormFields.Count);
        Assert.Equal(new[] { "First.Page", "Second.Page" }, logical.Catalog.FormFields.Select(field => field.Name).OrderBy(name => name).ToArray());
        PdfFormField secondField = Assert.Single(logical.Catalog.FormFields, field => field.Name == "Second.Page");
        Assert.Equal(new[] { 2 }, secondField.PageNumbers);
        Assert.Equal(new[] { "two" }, secondField.Values);
        Assert.Equal(2, logical.GetFormWidgets("Second.Page").Count);
        Assert.All(logical.GetFormWidgets("Second.Page"), widget => Assert.Equal(2, widget.PageNumber));
        Assert.Single(logical.GetFormWidgets("First.Page"));
        Assert.Empty(logical.GetFormWidgets("Third.Page"));
        Assert.Equal(3, logical.FormWidgets.Count);
        Assert.Equal(new[] { "Second.Page", "First.Page", "Second.Page" }, logical.FormWidgets.Select(widget => widget.FieldName).ToArray());
        Assert.Equal(3, logical.GetElements(PdfLogicalElementKind.FormWidget).Count);
        Assert.Contains(logical.Pages[0].Elements, element => element.Kind == PdfLogicalElementKind.FormWidget);
        Assert.Contains(logical.Pages[1].Elements, element => element.Kind == PdfLogicalElementKind.FormWidget);
        Assert.Contains(logical.Pages[2].Elements, element => element.Kind == PdfLogicalElementKind.FormWidget);

        PdfDocumentInfo fullInfo = PdfDocument.Load(pdf).Inspect();
        Assert.Contains("Third.Page", fullInfo.FormFieldNames);
        Assert.Equal(3, fullInfo.FormFields.Count);
    }

    [Fact]
    public void LoadPageRanges_FiltersNavigationObjectsToSelectedSourcePages() {
        byte[] pdf = BuildThreePageNavigationPdf();

        PdfDocumentReadResult logical = PdfDocumentReadResult.LoadPageRanges(pdf, PdfPageRange.ParseMany("2,1,2"));

        Assert.Equal(new[] { 2, 1, 2 }, logical.Pages.Select(page => page.PageNumber).ToArray());
        Assert.Equal(new[] { "First", "Second" }, logical.Catalog.NamedDestinations.Select(destination => destination.Name).OrderBy(name => name).ToArray());
        Assert.Equal(new[] { 1, 2 }, logical.Catalog.NamedDestinations.Select(destination => destination.PageNumber!.Value).OrderBy(pageNumber => pageNumber).ToArray());
        Assert.Equal(new[] { "First outline", "Second outline" }, logical.Catalog.Bookmarks.Select(outline => outline.Title).OrderBy(title => title).ToArray());
        Assert.Equal(new[] { 1, 2 }, logical.Catalog.Bookmarks.Select(outline => outline.PageNumber!.Value).OrderBy(pageNumber => pageNumber).ToArray());
        PdfBookmarkItem secondOutline = Assert.Single(logical.Catalog.Bookmarks, outline => outline.Title == "Second outline");
        Assert.Equal(PdfOpenActionDestinationMode.FitRectangle, secondOutline.DestinationMode);
        Assert.Equal(10D, secondOutline.DestinationLeft);
        Assert.Equal(20D, secondOutline.DestinationBottom);
        Assert.Equal(90D, secondOutline.DestinationRight);
        Assert.Equal(144D, secondOutline.DestinationTop);
        Assert.Null(logical.Catalog.OpenAction);

        PdfDocumentReadResult thirdPage = PdfDocumentReadResult.LoadPageRanges(pdf, PdfPageRange.From(3, 3));

        PdfNamedDestination thirdDestination = Assert.Single(thirdPage.Catalog.NamedDestinations);
        Assert.Equal("Third", thirdDestination.Name);
        Assert.Equal(3, thirdDestination.PageNumber);
        PdfBookmarkItem thirdOutline = Assert.Single(thirdPage.Catalog.Bookmarks);
        Assert.Equal("Third outline", thirdOutline.Title);
        Assert.Equal(3, thirdOutline.PageNumber);
        Assert.Equal(3, thirdPage.Catalog.OpenAction!.PageNumber);

        PdfDocumentInfo fullInfo = PdfDocument.Load(pdf).Inspect();

        Assert.Equal(3, fullInfo.NamedDestinations.Count);
        Assert.Equal(3, fullInfo.Bookmarks.Count);
        Assert.Equal(3, fullInfo.OpenAction!.PageNumber);
    }

    [Fact]
    public void LoadPageRanges_FiltersPageLabelsToSelectedSourcePages() {
        byte[] pdf = BuildThreePageLabelPdf();

        PdfDocumentReadResult pageTwo = PdfDocumentReadResult.LoadPageRanges(pdf, PdfPageRange.From(2, 2));

        PdfPageLabel inheritedLabel = Assert.Single(pageTwo.Catalog.PageLabels);
        Assert.Equal(1, inheritedLabel.StartPageIndex);
        Assert.Equal(2, inheritedLabel.StartPageNumber);
        Assert.Equal("D", inheritedLabel.Style);
        Assert.Equal("A-", inheritedLabel.Prefix);
        Assert.Equal(11, inheritedLabel.StartNumber);

        PdfDocumentReadResult selected = PdfDocumentReadResult.LoadPageRanges(pdf, PdfPageRange.ParseMany("3,1,3"));

        Assert.Equal(new[] { 3, 1, 3 }, selected.Pages.Select(page => page.PageNumber).ToArray());
        Assert.Equal(2, selected.Catalog.PageLabels.Count);
        Assert.Equal(new[] { 0, 2 }, selected.Catalog.PageLabels.Select(label => label.StartPageIndex).ToArray());
        Assert.Equal(new[] { "A-", "B-" }, selected.Catalog.PageLabels.Select(label => label.Prefix).ToArray());
        Assert.Equal(new[] { 10, 3 }, selected.Catalog.PageLabels.Select(label => label.StartNumber!.Value).ToArray());

        PdfDocumentInfo fullInfo = PdfDocument.Load(pdf).Inspect();

        Assert.Equal(2, fullInfo.PageLabels.Count);
        Assert.Equal(new[] { 0, 2 }, fullInfo.PageLabels.Select(label => label.StartPageIndex).ToArray());
        Assert.Equal(new[] { 10, 3 }, fullInfo.PageLabels.Select(label => label.StartNumber!.Value).ToArray());
    }

    [Fact]
    public void LogicalPowerPointSelection_ReportsOnlyEffectivePageLabels() {
        PdfDocumentReadResult full = PdfDocumentReadResult.Load(BuildThreePageLabelPdf(labelOnlyThirdPage: true));
        PdfDocumentInfo fullInfo = PdfDocument.Load(BuildThreePageLabelPdf(labelOnlyThirdPage: true)).Inspect();
        Assert.Equal(2, Assert.Single(fullInfo.PageLabels).StartPageIndex);

        PdfPowerPointExportOptions firstOptions = PdfPowerPointExportOptions.CreateEditableTables();
        firstOptions.ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1) };
        PdfPowerPointConversionResult first = full.ConvertToPowerPointWithEvidence(firstOptions);
        using (first.Value) {
            Assert.Equal(0, first.Report.SourceScope!.PageLabelCount);
            Assert.DoesNotContain(first.Warnings, static warning => warning.Code == "pdf-page-labels-not-reconstructed");
        }

        PdfPowerPointExportOptions thirdOptions = PdfPowerPointExportOptions.CreateEditableTables();
        thirdOptions.ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(3) };
        PdfPowerPointConversionResult third = full.ConvertToPowerPointWithEvidence(thirdOptions);
        using (third.Value) {
            Assert.Equal(1, third.Report.SourceScope!.PageLabelCount);
            Assert.Contains(third.Warnings, static warning => warning.Code == "pdf-page-labels-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }
    }

    [Fact]
    public void LogicalProjection_FiltersPageBoundDocumentObjectsLikeReadTimeSelection() {
        byte[] pdf = BuildThreePageLogicalPdf();
        PdfDocumentReadResult full = PdfDocumentReadResult.Load(pdf);
        PdfDocumentReadResult projected = full.ProjectPages(OfficePageSelector.From(1), nameof(OfficePageSelector));
        PdfDocumentReadResult selectedAtRead = PdfDocumentReadResult.LoadPageRanges(pdf, PdfPageRange.From(1, 1));

        Assert.Equal(selectedAtRead.Catalog.Bookmarks.Count, projected.Catalog.Bookmarks.Count);
        Assert.Equal(selectedAtRead.Catalog.NamedDestinations.Select(static item => item.Name),
            projected.Catalog.NamedDestinations.Select(static item => item.Name));
        Assert.Equal(selectedAtRead.Catalog.FormFields.Count, projected.Catalog.FormFields.Count);
        Assert.Equal(selectedAtRead.Catalog.CatalogActions.Count, projected.Catalog.CatalogActions.Count);
        Assert.Equal(selectedAtRead.Catalog.Attachments.Count, projected.Catalog.Attachments.Count);
    }

    [Fact]
    public void LoadPageRanges_ReadsCompleteSeekableStreamAndRestoresPosition() {
        byte[] pdf = BuildThreePageLogicalPdf();
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pdf-logical-ranges-" + Guid.NewGuid().ToString("N") + ".pdf");

        try {
            File.WriteAllBytes(path, pdf);

            PdfDocumentReadResult fromPath = PdfDocumentReadResult.LoadPageRanges(path, PdfPageRange.From(2, 2));
            using var stream = new MemoryStream(pdf);
            stream.Position = pdf.Length / 2;
            long originalPosition = stream.Position;
            PdfDocumentReadResult fromStream = PdfDocumentReadResult.LoadPageRanges(stream, PdfPageRange.From(1, 1));

            Assert.Equal(2, Assert.Single(fromPath.Pages).PageNumber);
            Assert.Contains(fromPath.TextBlocks, block => block.Text.Contains("Second logical page", StringComparison.Ordinal));
            Assert.Equal(1, Assert.Single(fromStream.Pages).PageNumber);
            Assert.Contains(fromStream.TextBlocks, block => block.Text.Contains("First logical page", StringComparison.Ordinal));
            Assert.Equal(originalPosition, stream.Position);
        } finally {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }
    }

    [Fact]
    public void LoadPageRanges_RejectsInvalidInputs() {
        byte[] pdf = BuildThreePageLogicalPdf();

        Assert.Throws<ArgumentNullException>(() => PdfDocumentReadResult.LoadPageRanges((byte[])null!, PdfPageRange.From(1, 1)));
        Assert.Throws<ArgumentNullException>(() => PdfDocumentReadResult.LoadPageRanges((string)null!, PdfPageRange.From(1, 1)));
        Assert.Throws<ArgumentException>(() => PdfDocumentReadResult.LoadPageRanges(" ", PdfPageRange.From(1, 1)));
        Assert.Throws<ArgumentNullException>(() => PdfDocumentReadResult.LoadPageRanges((Stream)null!, PdfPageRange.From(1, 1)));
        Assert.Throws<ArgumentNullException>(() => PdfDocumentReadResult.LoadPageRanges(pdf, (PdfPageRange[])null!));
        Assert.Throws<ArgumentException>(() => PdfDocumentReadResult.LoadPageRanges(pdf));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocumentReadResult.LoadPageRanges(pdf, default(PdfPageRange)));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocumentReadResult.LoadPageRanges(pdf, PdfPageRange.From(4, 4)));
        Assert.Throws<ArgumentNullException>(() => PdfDocumentReadResult.FromPageRanges((PdfReadDocument)null!, PdfPageRange.From(1, 1)));
    }
}
