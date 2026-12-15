using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public partial class PowerPointImageExportTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SelectedSlideExportsRetainOriginalIdentityAndBatchPosition(bool streaming) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(80),OfficeIMO.OfficeLength.Points(60));
        for (int i = 0; i < 3; i++) presentation.AddSlide();
        var options = new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg, PageSelector = OfficePageSelector.Parse("1,3") };
        var results = new List<OfficeImageExportResult>();
        if (streaming) results.AddRange(presentation.ToImages(options));
        else results.AddRange(presentation.ToImages(options));
        Assert.Equal(2, results.Count);
        for (int index = 0; index < results.Count; index++) {
            Assert.Equal(index, results[index].SequenceIndex);
            Assert.Equal(2, results[index].SequenceCount);
            Assert.Equal("Slide " + (index == 0 ? 1 : 3), results[index].Name);
            Assert.Equal("PowerPoint slide " + (index == 0 ? 1 : 3), results[index].Source);
            Assert.NotEmpty(results[index].Bytes);
        }

        options.PageSelector = OfficePageSelector.Parse("3,1,3");
        var ordered = new List<OfficeImageExportResult>();
        if (streaming) ordered.AddRange(presentation.ToImages(options));
        else ordered.AddRange(presentation.ToImages(options));
        Assert.Equal(new[] { "Slide 3", "Slide 1", "Slide 3" }, ordered.Select(image => image.Name));
        options.PageSelector = null;

        options.MaxOutputs = 1;
        results.Clear();
        var failure = Assert.Throws<OfficeLimitExceededException>(() => {
            if (streaming) results.AddRange(presentation.ToImages(options));
            else results.AddRange(presentation.ToImages(options));
        });
        Assert.Equal(nameof(options.MaxOutputs), failure.LimitName);
        Assert.Empty(results);

        options.MaxOutputs = 2;
        presentation.Slides[1].Hidden = true;
        Assert.Equal(2, presentation.ToImages(options).Count);
        options.Content |= PowerPointSlideImageContent.HiddenSlides;
        results.Clear();
        Assert.Throws<OfficeLimitExceededException>(() => results.AddRange(presentation.ToImages(options)));
        Assert.Empty(results);
    }

    [Fact]
    public void ParallelBatchExportMatchesSequentialOutputInSelectorOrder() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(80),OfficeIMO.OfficeLength.Points(60));
        for (int i = 0; i < 5; i++) presentation.AddSlide().AddTextBox("Slide " + (i + 1));
        var options = new PowerPointImageExportOptions { PageSelector = OfficePageSelector.Parse("5,2,4,1,3") };
        IReadOnlyList<OfficeImageExportResult> sequential = presentation.ToImages(options);
        options.MaxDegreeOfParallelism = 3;
        IReadOnlyList<OfficeImageExportResult> parallel = presentation.ToImages(options);

        Assert.Equal(new[] { "Slide 5", "Slide 2", "Slide 4", "Slide 1", "Slide 3" }, parallel.Select(image => image.Name));
        Assert.Equal(sequential.Select(image => image.Bytes), parallel.Select(image => image.Bytes));
    }

    [Fact]
    public void VisualSnapshotEnforcesItsPublicTimeoutContract() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var slide = presentation.AddSlide();
        Assert.Throws<OfficeImageExportTimeoutException>(() => slide.CreateVisualSnapshot(
            new PowerPointImageExportOptions { RenderTimeout = TimeSpan.FromTicks(1) }));
    }
}
