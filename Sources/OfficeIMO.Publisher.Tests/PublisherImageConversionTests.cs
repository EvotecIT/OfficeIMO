using System.Threading.Tasks;
using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher.Tests;

public sealed class PublisherImageConversionTests {
    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Svg)]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Tiff)]
    [InlineData(OfficeImageExportFormat.Webp)]
    public async Task SharedImageOptionsUsePointCoordinatesAndPreserveSourceDiagnostics(OfficeImageExportFormat format) {
        PublisherDocument document = PublisherDocument.Create(new PublisherCreateOptions { Width = OfficeLength.Points(72), Height = OfficeLength.Points(36) });
        var options = new PublisherImageExportOptions { Scale = 1.5, Format = format };
        OfficeImageExportResult image = Assert.Single((await document.ToImagesAsync(options)).Value);
        Assert.Equal((144, 72), (image.Width, image.Height));
        Assert.Equal("Publisher", image.Source);
        Assert.Equal(document.ReadReport.Diagnostics.Select(diagnostic => diagnostic.Code), image.CreateReport().Diagnostics.Select(diagnostic => diagnostic.Code));
        Assert.Equal(1.5D, options.Scale);
    }

    [Fact]
    public void ParallelPageRenderingKeepsSelectorOrder() {
        PublisherDocument document = PublisherDocument.Load(PublisherNativeTests.Fixture("Sample.pub"));
        var sequential = document.ToImages(new PublisherImageExportOptions { PageSelector = OfficePageSelector.Parse("2,1") });
        var parallel = document.ToImages(new PublisherImageExportOptions { PageSelector = OfficePageSelector.Parse("2,1"), MaxDegreeOfParallelism = 2 });
        Assert.Equal(new[] { document.Pages[1].Name, document.Pages[0].Name }, sequential.Select(image => image.Name));
        Assert.Equal(sequential.Select(image => image.Bytes), parallel.Select(image => image.Bytes));
    }

    [Fact]
    public void PointSizedSvgKeepsThePhysicalPageSizeAndPrefixesResourceIds() {
        PublisherDocument document = PublisherDocument.Create(new PublisherCreateOptions { Width = OfficeLength.Points(72), Height = OfficeLength.Points(36) });
        var options = new PublisherImageExportOptions { Format = OfficeImageExportFormat.Svg, SvgSizeUnit = OfficeSvgSizeUnit.Point, SvgResourceIdPrefix = "page-1-" };
        OfficeImageExportResult image = Assert.Single(document.ToImages(options));
        var svg = System.Xml.Linq.XElement.Parse(System.Text.Encoding.UTF8.GetString(image.Bytes));
        Assert.Equal(("72pt", "36pt"), ((string?)svg.Attribute("width"), (string?)svg.Attribute("height")));
        Assert.All(svg.Descendants().Select(element => (string?)element.Attribute("id")).OfType<string>(), id => Assert.StartsWith("page-1-", id));
        Assert.Throws<ArgumentException>(() => document.ToImages(new PublisherImageExportOptions { SvgResourceIdPrefix = "bad prefix" }));
    }
}
