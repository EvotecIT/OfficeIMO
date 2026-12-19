using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Publisher.Pdf;

namespace OfficeIMO.Publisher.Tests;

public sealed class PublisherPictureEditingTests {
    [Fact]
    public void Native_picture_replacement_and_bounds_reach_current_svg_and_pdf_without_mutating_snapshots() {
        PublisherDocument document = PublisherDocument.Load(PublisherNativeTests.Fixture("NativeComparison/Image/native-image.pub"));
        PublisherPage oldPage = Assert.Single(document.Pages);
        PublisherPicture original = Assert.Single(oldPage.Pictures);
        Assert.True(original.CanEdit, original.EditLimitation);
        Assert.Equal(72, original.XPoints, 5); Assert.Equal(72, original.YPoints, 5);
        Assert.Equal(96, original.WidthPoints, 5); Assert.Equal(96, original.HeightPoints, 5);
        PublisherImage originalAsset = Assert.Single(document.ImageAssets);
        byte[] originalBytes = originalAsset.ToBytes();
        var sourceReport = document.SourceReadReport;
        byte[] replacement = PublisherPictureEditingFixture.Image(OfficeColor.FromRgb(0, 255, 0));
        byte[] expected = (byte[])replacement.Clone();
        string before = document.ToSvg();
        string oldDrawing = OfficeDrawingSvgExporter.ToSvg(oldPage.CreateDrawing());
        document.ReplacePictureImage(original.Id, replacement);
        Array.Clear(replacement, 0, replacement.Length);
        document.SetPictureBounds(original.Id, OfficeLength.Points(36), OfficeLength.Points(48), OfficeLength.Points(120), OfficeLength.Points(84));
        PublisherPicture current = Assert.Single(document.Pages[0].Pictures);
        Assert.Equal(original.Id, current.Id); Assert.Equal(original.PageId, current.PageId);
        Assert.Equal(original.Crop, current.Crop);
        Assert.Equal(36, current.XPoints); Assert.Equal(48, current.YPoints);
        Assert.Equal(120, current.WidthPoints); Assert.Equal(84, current.HeightPoints);
        Assert.Equal(new OfficePoint(36, 48), current.PageTransform.TransformPoint(new OfficePoint(0, 0)));
        Assert.NotEqual(original.ImageId, current.ImageId);
        Assert.Equal(expected, document.ImageAssets.Single(image => image.Id == current.ImageId).ToBytes());
        Assert.Equal(originalBytes, originalAsset.ToBytes());
        Assert.Equal(72, original.XPoints, 5); Assert.Equal(originalAsset.Id, original.ImageId);
        Assert.Equal(oldDrawing, OfficeDrawingSvgExporter.ToSvg(oldPage.CreateDrawing()));
        Assert.Contains(Convert.ToBase64String(expected), document.ToSvg());
        Assert.NotEqual(before, document.ToSvg());
        Assert.Same(sourceReport, document.SourceReadReport);
        using PdfDocument readPdf = PublisherNativeTests.ExportAndReloadPdf(document);
        PdfImagePlacement placement = Assert.Single(Assert.Single(readPdf.Pages).GetImagePlacements());
        Assert.Equal(36, placement.X, 4); Assert.Equal(120, placement.Width, 4); Assert.Equal(84, placement.Height, 4);
        Assert.Single(readPdf.Images.Extract());
        OfficeDrawing copy = document.Pages[0].CreateDrawing();
        copy.AddShape(OfficeShape.Rectangle(10, 10), 0, 0);
        Assert.DoesNotContain(PublisherNativeTests.Elements(document.Pages[0].CreateDrawing()).OfType<OfficeDrawingShape>(), shape => shape.Shape.Width == 10);
    }

    [Fact]
    public void Replacement_changes_one_shared_placement_and_master_edits_reach_each_referring_page() {
        PublisherDocument document = PublisherPictureEditingFixture.Create();
        PublisherPage oldPage = document.Pages[0], oldMaster = Assert.Single(document.MasterPages);
        PublisherPicture[] oldPictures = oldPage.Pictures.ToArray();
        string[] paintOrder = PublisherNativeTests.Elements(oldPage.CreateDrawing()).OfType<OfficeDrawingImage>()
            .Select(image => image.SourceElementIds!.Single()).ToArray();
        Assert.Equal(new uint[] { 101, 102 }, oldPictures.Select(picture => picture.Id));
        Assert.All(oldPictures, picture => Assert.Equal(1, picture.ImageId));
        byte[] green = PublisherPictureEditingFixture.Image(OfficeColor.FromRgb(0, 255, 0));
        document.ReplacePictureImage(101, green);
        Assert.NotEqual(1, document.Pages[0].Pictures[0].ImageId);
        Assert.Equal(1, document.Pages[0].Pictures[1].ImageId);
        Assert.Equal(1, document.MasterPages[0].Pictures[0].ImageId);
        Assert.Equal(green, Painted(document.Pages[0], 101).Bytes);
        Assert.NotEqual(green, Painted(document.Pages[0], 102).Bytes);
        Assert.Equal(new uint[] { 101, 102 }, document.Pages[0].Pictures.Select(picture => picture.Id));
        Assert.Equal(paintOrder, PublisherNativeTests.Elements(document.Pages[0].CreateDrawing()).OfType<OfficeDrawingImage>()
            .Select(image => image.SourceElementIds!.Single()));
        byte[] blue = PublisherPictureEditingFixture.Image(OfficeColor.FromRgb(0, 0, 255));
        document.ReplacePictureImage(103, blue);
        document.SetPictureBounds(103, OfficeLength.Points(24), OfficeLength.Points(160), OfficeLength.Points(90), OfficeLength.Points(60));
        PublisherPicture masterPicture = Assert.Single(document.MasterPages[0].Pictures);
        Assert.Equal(20U, masterPicture.PageId);
        Assert.All(document.Pages, page => {
            Assert.Equal(20U, page.MasterPageId);
            Assert.DoesNotContain(page.Pictures, picture => picture.Id == 103);
            Assert.Equal(blue, Painted(page, 103).Bytes);
            Assert.Equal(24, Painted(page, 103).Projection.Placement.X);
            Assert.Equal(160, Painted(page, 103).Projection.Placement.Y);
        });
        Assert.Equal(1, oldMaster.Pictures[0].ImageId);
        Assert.All(oldPictures, picture => Assert.Equal(1, picture.ImageId));
        Assert.Equal(300, document.Pages[0].WidthPoints); Assert.Equal(300, document.MasterPages[0].HeightPoints);
        Assert.Contains(Convert.ToBase64String(blue), document.ToSvg(0));
        Assert.Contains(Convert.ToBase64String(blue), document.ToSvg(1));
        using PdfDocument pdf = PublisherNativeTests.ExportAndReloadPdf(document);
        Assert.Equal(2, pdf.Pages.Count);
    }

    [Theory]
    [InlineData("effects")]
    [InlineData("hidden")]
    [InlineData("rotation")]
    [InlineData("reflected")]
    [InlineData("grouped")]
    [InlineData("nonrectangular")]
    [InlineData("unresolved")]
    [InlineData("no-anchor")]
    [InlineData("invalid-crop")]
    [InlineData("full-edge-crop")]
    public void Unsupported_picture_edits_are_explicit_and_leave_readable_state_unchanged(string restriction) {
        PublisherDocument document = PublisherPictureEditingFixture.Create(restriction: restriction);
        PublisherPicture picture = document.Pages[0].Pictures.Single(item => item.Id == 101);
        Assert.False(picture.CanEdit); Assert.False(string.IsNullOrEmpty(picture.EditLimitation));
        Assert.Contains(document.ReadReport.Diagnostics, diagnostic => diagnostic.Code == "PUB_PICTURE_EDIT_UNSUPPORTED"
            && diagnostic.Location == "Contents/object/101" && diagnostic.Message == picture.EditLimitation);
        var pages = document.Pages; var images = document.ImageAssets; string before = document.ToSvg();
        Assert.Throws<NotSupportedException>(() => document.SetPictureBounds(101, OfficeLength.Points(10), OfficeLength.Points(10), OfficeLength.Points(50), OfficeLength.Points(50)));
        Assert.Throws<NotSupportedException>(() => document.SetPictureCrop(101, default));
        Assert.Throws<NotSupportedException>(() => document.ReplacePictureImage(101, PublisherPictureEditingFixture.Image(OfficeColor.Black)));
        Assert.Same(pages, document.Pages); Assert.Same(images, document.ImageAssets); Assert.Equal(before, document.ToSvg());
        Assert.NotNull(Painted(document.Pages[0], 102));
    }

    [Fact]
    public void Invalid_content_geometry_unknown_identity_and_cancellation_leave_current_picture_state_usable() {
        PublisherDocument document = PublisherPictureEditingFixture.Create();
        var pages = document.Pages; var images = document.ImageAssets; var report = document.ReadReport;
        string before = document.ToSvg();
        Assert.Throws<ArgumentNullException>(() => document.ReplacePictureImage(101, null!));
        Assert.Throws<ArgumentException>(() => document.ReplacePictureImage(101, new byte[] { 1, 2, 3 }));
        byte[] truncated = PublisherPictureEditingFixture.Image(OfficeColor.Black).Take(33).ToArray();
        Assert.Throws<ArgumentException>(() => document.ReplacePictureImage(101, truncated));
        Assert.Throws<ArgumentOutOfRangeException>(() => document.SetPictureBounds(101, OfficeLength.Points(1), OfficeLength.Points(1), OfficeLength.Points(0), OfficeLength.Points(20)));
        Assert.Throws<ArgumentOutOfRangeException>(() => OfficeLength.Points(double.NaN));
        Assert.Throws<ArgumentOutOfRangeException>(() => document.SetPictureBounds(999, OfficeLength.Points(1), OfficeLength.Points(1), OfficeLength.Points(20), OfficeLength.Points(20)));
        Assert.Throws<ArgumentOutOfRangeException>(() => document.ReplacePictureImage(999, PublisherPictureEditingFixture.Image(OfficeColor.Black)));
        using var source = new CancellationTokenSource(); source.Cancel();
        Assert.Throws<OperationCanceledException>(() => document.SetPictureBounds(101, OfficeLength.Points(1), OfficeLength.Points(1), OfficeLength.Points(20), OfficeLength.Points(20), source.Token));
        Assert.Throws<OperationCanceledException>(() => document.ReplacePictureImage(101, PublisherPictureEditingFixture.Image(OfficeColor.Black), source.Token));
        Assert.Same(pages, document.Pages); Assert.Same(images, document.ImageAssets); Assert.Same(report, document.ReadReport);
        Assert.Equal(before, document.ToSvg());
        document.SetPictureBounds(101, OfficeLength.Points(-12), OfficeLength.Points(40), OfficeLength.Points(60), OfficeLength.Points(60));
        Assert.Equal(-12, document.Pages[0].Pictures[0].XPoints);
        Assert.Contains(document.ReadReport.Diagnostics, diagnostic => diagnostic.Code == "PUB_PAGE_BLEED_CLIPPED"
            && diagnostic.Location == "Contents/object/101");
    }

    [Fact]
    public void Replacement_reserves_missing_native_asset_slots_and_does_not_resolve_an_unrelated_picture() {
        PublisherDocument document = PublisherPictureEditingFixture.Create(restriction: "unresolved-sibling");
        Assert.DoesNotContain(PublisherNativeTests.Elements(document.Pages[0].CreateDrawing()).OfType<OfficeDrawingImage>(),
            image => image.SourceElementIds?.Contains("publisher-object-102") == true);
        byte[] replacement = PublisherPictureEditingFixture.Image(OfficeColor.Black);
        document.ReplacePictureImage(101, replacement);
        int imageId = document.Pages[0].Pictures.Single(picture => picture.Id == 101).ImageId!.Value;
        Assert.DoesNotContain(imageId, new[] { 1, 2, 3, 4 });
        Assert.Equal(replacement, Painted(document.Pages[0], 101).Bytes);
        Assert.Equal(2, document.Pages[0].Pictures.Single(picture => picture.Id == 102).ImageId);
        Assert.DoesNotContain(PublisherNativeTests.Elements(document.Pages[0].CreateDrawing()).OfType<OfficeDrawingImage>(),
            image => image.SourceElementIds?.Contains("publisher-object-102") == true);
        Assert.Contains(document.ReadReport.Diagnostics, diagnostic => diagnostic.Code == "PUB_IMAGE_REFERENCE_UNRESOLVED"
            && diagnostic.Location == "Contents/object/102");
    }

    [Fact]
    public void Picture_movement_recalculates_existing_story_wrap_from_current_semantic_bounds() {
        PublisherDocument document = PublisherPictureEditingFixture.Create(withWrapping: true);
        string story = Assert.Single(document.TextStories).Text;
        OfficeDrawingRichText[] Regions() => PublisherNativeTests.Elements(document.Pages[0].CreateDrawing())
            .OfType<OfficeDrawingRichText>().Where(region => region.SourceElementIds?.Contains("publisher-object-201") == true).ToArray();
        OfficeDrawingRichText[] before = Regions();
        Assert.True(before.Length > 1);
        document.SetPictureBounds(101, OfficeLength.Points(280), OfficeLength.Points(30), OfficeLength.Points(72), OfficeLength.Points(72));
        OfficeDrawingRichText[] after = Regions();
        Assert.NotEmpty(after);
        Assert.All(after, region => Assert.True(region.Width > before.Min(item => item.Width)));
        Assert.Equal(story, string.Concat(after.Select(PublisherNativeTests.Text)));
        Assert.Equal(story, Assert.Single(document.TextStories).Text);
        Assert.Equal(new uint[] { 101 }, Assert.Single(document.Pages[0].TextFrames).WrapObjectIds);
        Assert.Equal(280, document.Pages[0].Pictures[0].XPoints);
    }

    [Fact]
    public void Replacement_obeys_pixel_and_projection_budgets_and_releases_superseded_edit_assets() {
        PublisherDocument document = PublisherPictureEditingFixture.Create(new PublisherLoadOptions { MaxRasterPixels = 4 });
        var pages = document.Pages;
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ReplacePictureImage(101, PublisherPictureEditingFixture.Image(OfficeColor.Black, 3, 2)));
        Assert.Same(pages, document.Pages);
        document.ReplacePictureImage(101, PublisherPictureEditingFixture.Image(OfficeColor.Black));
        int oldEditId = document.Pages[0].Pictures[0].ImageId!.Value;
        document.ReplacePictureImage(101, PublisherPictureEditingFixture.Image(OfficeColor.White));
        Assert.DoesNotContain(document.ImageAssets, image => image.Id == oldEditId);
        Assert.Contains(document.ImageAssets, image => image.Id == 1);
        Assert.Equal(2, document.ImageAssets.Count);
        Assert.Equal(1, document.Pages[0].Pictures[1].ImageId);

        int sourceBytes = PublisherPictureEditingFixture.Image(OfficeColor.FromRgb(255, 0, 0)).Length;
        PublisherDocument bounded = PublisherPictureEditingFixture.Create(new PublisherLoadOptions { MaxTotalImageBytes = sourceBytes * 12 });
        byte[] padded = PublisherPictureWorkFixture.PaddedPng();
        var boundedPages = bounded.Pages; string before = bounded.ToSvg();
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => bounded.ReplacePictureImage(101, padded));
        Assert.Same(boundedPages, bounded.Pages); Assert.Equal(before, bounded.ToSvg());

        PublisherDocument projectionBounded = PublisherPictureEditingFixture.Create(new PublisherLoadOptions { MaxTotalImageBytes = sourceBytes * 9 });
        var projectionPages = projectionBounded.Pages; var projectionImages = projectionBounded.ImageAssets;
        string projectionBefore = projectionBounded.ToSvg();
        PublisherLimitAssert.Throws("MaxTotalImageBytes", () => projectionBounded.ReplacePictureImage(101, PublisherPictureEditingFixture.Image(OfficeColor.White)));
        Assert.Same(projectionPages, projectionBounded.Pages); Assert.Same(projectionImages, projectionBounded.ImageAssets);
        Assert.Equal(projectionBefore, projectionBounded.ToSvg());
    }

    private static OfficeDrawingImage Painted(PublisherPage page, uint id) => PublisherNativeTests.Elements(page.CreateDrawing())
        .OfType<OfficeDrawingImage>().Single(image => image.SourceElementIds?.Contains("publisher-object-" + id) == true);
}
