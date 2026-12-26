using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfWatermarkWorkflowTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InteractionIdentifiesThePaintedWatermarkWithoutLabelingOrdinaryContent(bool image) {
        var settings = Options(image);
        byte[] source = PdfDocument.Load(Source()).Edited(copy => copy.Stamp.Watermark(settings)).ToBytes();
        var map = PdfPageInteractionMap.Create(source, 2);
        var watermark = map.Regions.Where(region => region.WatermarkId == settings.Id).ToArray();
        Assert.NotEmpty(watermark);
        Assert.All(watermark, region => Assert.Equal(image ? PdfInteractionKind.Image : PdfInteractionKind.Text, region.Kind));
        Assert.Contains(map.TextRegions, region => region.WatermarkId is null);
        Assert.All(PdfPageInteractionMap.Create(source, 1).Regions, region => Assert.Null(region.WatermarkId));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CenteredWatermarkFitsPagesSmallerThanItsBox(bool image) {
        byte[] narrow = PdfDocument.Create(document => document.Page(page => page
            .Size(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(80))
            .Margin(global::OfficeIMO.OfficeLength.Points(10))
            .Content(content => content.Paragraph("Label")))).ToBytes();
        var settings = new PdfWatermarkOptions {
            Text = "CONFIDENTIAL", FontSize = global::OfficeIMO.OfficeLength.Points(42), Rotation = 0,
            ImageBytes = image ? PdfPngTestImages.CreateRgbPng(240, 20, 20) : null
        };

        byte[] stamped = PdfDocument.Load(narrow).Edited(copy => copy.Stamp.Watermark(settings)).ToBytes();

        var regions = PdfPageInteractionMap.Create(stamped, 1).Regions.Where(item => item.WatermarkId == settings.Id).ToArray();
        Assert.NotEmpty(regions);
        double left = regions.Min(item => item.Quad.Left), right = regions.Max(item => item.Quad.Right);
        Assert.InRange((left + right) / 2D, 95D, 105D);
        Assert.Equal(settings.Width, Assert.Single(PdfDocument.Load(stamped).Stamp.ReadWatermarks()).Width);
        // Text shrinks with its box instead of wrapping and being clipped.
        if (!image) Assert.Contains("CONFIDENTIAL", PdfDocument.Load(stamped).ExtractText());
    }

    [Theory]
    [InlineData(false, 0D)]
    [InlineData(false, -45D)]
    [InlineData(true, -45D)]
    [InlineData(true, 90D)]
    public void PageShareSizesTheWatermarkToTheSmallestTargetPage(bool image, double rotation) {
        byte[] source = PdfDocument.Create(document => {
            foreach ((double width, double height) in new[] { (600D, 800D), (200D, 300D), (90D, 40D) }) document.Page(page => page
                .Size(global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height))
                .Margin(global::OfficeIMO.OfficeLength.Points(5)).Content(content => content.Paragraph("A")));
        }).ToBytes();
        var settings = new PdfWatermarkOptions {
            Text = "DRAFT", PageShare = 0.9D, Rotation = rotation, TargetPages = global::OfficeIMO.OfficePageSelector.Parse("1-2"),
            ImageBytes = image ? PdfPngTestImages.CreateRgbPng(240, 20, 20) : null
        };

        byte[] stamped = PdfDocument.Load(source).Edited(copy => copy.Stamp.Watermark(settings)).ToBytes();

        var regions = PdfPageInteractionMap.Create(stamped, 2).Regions.Where(item => item.WatermarkId == settings.Id).ToArray();
        double left = regions.Min(item => item.Quad.Left), right = regions.Max(item => item.Quad.Right);
        double top = regions.Min(item => item.Quad.Top), bottom = regions.Max(item => item.Quad.Bottom);
        Assert.True(left >= 0D && right <= 200D && top >= 0D && bottom <= 300D, $"{left}-{right} x {top}-{bottom}");
        Assert.True(right - left > 90D, $"The watermark is only {right - left} points wide.");
        // The PDF keeps the size, so revising the watermark doesn't resize it.
        Assert.Null(Assert.Single(PdfDocument.Load(stamped).Stamp.ReadWatermarks()).PageShare);
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocument.Load(source).Stamp.Watermark(new PdfWatermarkOptions { PageShare = 1.1D }));
    }

    [Theory]
    [InlineData("tif")]
    [InlineData("jpg")]
    public void FromImageUsesTheDisplayedOrientation(string format) {
        var stored = new global::OfficeIMO.Drawing.OfficeRasterImage(96, 48, global::OfficeIMO.OfficeColor.Red);
        byte[] encoded = format == "tif" ? global::OfficeIMO.Drawing.OfficeTiffCodec.Encode(stored) : global::OfficeIMO.Drawing.OfficeJpegCodec.Encode(stored);
        var metadata = global::OfficeIMO.Drawing.OfficeImageMetadata.Read(encoded);
        metadata.SetExifValue(global::OfficeIMO.Drawing.OfficeExifTag.Orientation, (ushort)6);

        PdfWatermarkOptions watermark = PdfWatermarkOptions.FromImage(global::OfficeIMO.Drawing.OfficeImageMetadata.Apply(encoded, metadata));

        Assert.Equal(48D, watermark.Width.ToPoints(), 3);
        Assert.Equal(96D, watermark.Height.ToPoints(), 3);
    }

    [Fact]
    public void RevisionRetainsResourcesWhenUnusedFormExceedsUsageAnalysisLimit() {
        var settings = Options(false);
        byte[] first = PdfDocument.Load(Source()).Edited(copy => copy.Stamp.Watermark(settings)).ToBytes();
        var (objects, trailer) = PdfSyntax.ParseObjects(first, null);
        var read = PdfReadDocument.Open(first);
        var page = (PdfDictionary)objects[read.Pages[1].ObjectNumber].Value;
        var resources = (PdfDictionary)PdfObjectLookup.Resolve(objects, page.Items["Resources"])!;
        var xObjects = (PdfDictionary)PdfObjectLookup.Resolve(objects, resources.Items["XObject"])!;
        int number = objects.Keys.Max() + 1;
        var form = new PdfDictionary();
        form.Items["Type"] = new PdfName("XObject");
        form.Items["Subtype"] = new PdfName("Form");
        objects[number] = new PdfIndirectObject(number, 0, new PdfStream(form,
            System.Text.Encoding.ASCII.GetBytes(string.Concat(Enumerable.Repeat("q Q\n", 200)))));
        xObjects.Items["UnusedComplexForm"] = new PdfReference(number, 0);
        byte[] source = PdfPageExtractor.ExtractPages(objects, read.UncheckedMetadata, read.Pages.Select(item => item.ObjectNumber).ToArray(),
            catalogState: PdfPageExtractor.ExtractCatalogRewriteState(objects, trailer));

        settings.Text = "UPDATED";
        byte[] revised = PdfDocument.Load(source, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxContentOperations = 100 }
        }).Edited(copy => copy.Stamp.Watermark(settings)).ToBytes();
        Assert.Contains("UPDATED", PdfDocument.Load(revised).Read().Text);
        var (outputObjects, _) = PdfSyntax.ParseObjects(revised, null);
        var outputPage = (PdfDictionary)outputObjects[PdfReadDocument.Open(revised).Pages[1].ObjectNumber].Value;
        var outputResources = (PdfDictionary)PdfObjectLookup.Resolve(outputObjects, outputPage.Items["Resources"])!;
        var outputForms = (PdfDictionary)PdfObjectLookup.Resolve(outputObjects, outputResources.Items["XObject"])!;
        Assert.Contains("UnusedComplexForm", outputForms.Items.Keys);
        Assert.True(outputForms.Items.Count >= xObjects.Items.Count);
    }

    [Fact]
    public void RevisionStopsOptionalResourcePruningAtAggregateDecodeLimit() {
        var settings = Options(false);
        byte[] first = PdfDocument.Load(Source()).Edited(copy => copy.Stamp.Watermark(settings)).ToBytes();
        var (objects, trailer) = PdfSyntax.ParseObjects(first, null);
        var read = PdfReadDocument.Open(first);
        int nextNumber = objects.Keys.Max() + 1;
        for (int index = 0; index < 3; index++) {
            var form = new PdfDictionary();
            form.Items["Type"] = new PdfName("XObject");
            form.Items["Subtype"] = new PdfName("Form");
            form.Items["Filter"] = new PdfName("FlateDecode");
            objects[nextNumber] = new PdfIndirectObject(nextNumber, 0, new PdfStream(
                form, Deflate(System.Text.Encoding.ASCII.GetBytes(new string(' ', 256)))));
            nextNumber++;
        }
        byte[] source = PdfPageExtractor.ExtractPages(
            objects,
            read.UncheckedMetadata,
            read.Pages.Select(item => item.ObjectNumber).ToArray(),
            catalogState: PdfPageExtractor.ExtractCatalogRewriteState(objects, trailer));

        settings.Text = "UPDATED";
        byte[] revised = PdfDocument.Load(source, new PdfLoadOptions {
            Limits = new PdfReadLimits {
                MaxDecodedStreamBytes = 512,
                MaxTotalDecodedStreamBytes = 512
            }
        }).Edited(copy => copy.Stamp.Watermark(settings)).ToBytes();

        Assert.Contains("UPDATED", PdfDocument.Load(revised).Read().Text);
        var (revisedObjects, _) = PdfSyntax.ParseObjects(revised, null);
        Assert.True(revisedObjects.Values.Count(item =>
            ResourceDictionary(item.Value)?.Get<PdfStringObj>("OfficeIMOWatermarkResource") is not null) > 2);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("Do")]
    [InlineData("gs")]
    public void RevisionRetainsResourcesUsedByOtherPageContent(string? splitOperator) {
        var settings = Options(false);
        settings.Text = "PRIOR";
        byte[] first = PdfDocument.Load(Source()).Edited(copy => copy.Stamp.Watermark(settings)).ToBytes();
        var (objects, trailer) = PdfSyntax.ParseObjects(first, null);
        var read = PdfReadDocument.Open(first);
        var page = (PdfDictionary)objects[read.Pages[1].ObjectNumber].Value;
        var contents = (PdfArray)PdfObjectLookup.Resolve(objects, page.Items["Contents"])!;
        var watermark = Assert.Single(contents.Items.Select(item => PdfObjectLookup.Resolve(objects, item)).OfType<PdfStream>(),
            stream => stream.Dictionary.Get<PdfStringObj>("OfficeIMOWatermarkId")?.Value == settings.Id);
        int additionalNumber = objects.Keys.Max() + 1;
        objects[additionalNumber] = new PdfIndirectObject(additionalNumber, 0, new PdfStream(new PdfDictionary(), watermark.Data));
        contents.Items.Add(new PdfReference(additionalNumber, 0));
        byte[] shared = PdfPageExtractor.ExtractPages(objects, read.UncheckedMetadata, read.Pages.Select(item => item.ObjectNumber).ToArray(),
            catalogState: PdfPageExtractor.ExtractCatalogRewriteState(objects, trailer));
        settings.Text = "UPDATED";
        byte[] expected = Render(PdfDocument.Load(shared).Edited(copy => copy.Stamp.Watermark(settings)).ToBytes(), 2);
        if (splitOperator is not null) {
            string invocation = System.Text.Encoding.ASCII.GetString(watermark.Data);
            int split = invocation.IndexOf(" " + splitOperator, StringComparison.Ordinal) + 1;
            Assert.True(split > 0, "Fixture must contain the selected resource operator.");
            objects[additionalNumber] = new PdfIndirectObject(additionalNumber, 0, new PdfStream(new PdfDictionary(),
                System.Text.Encoding.ASCII.GetBytes(invocation.Substring(0, split))));
            objects[additionalNumber + 1] = new PdfIndirectObject(additionalNumber + 1, 0, new PdfStream(new PdfDictionary(),
                System.Text.Encoding.ASCII.GetBytes(invocation.Substring(split))));
            contents.Items.Add(new PdfReference(additionalNumber + 1, 0));
            shared = PdfPageExtractor.ExtractPages(objects, read.UncheckedMetadata, read.Pages.Select(item => item.ObjectNumber).ToArray(),
                catalogState: PdfPageExtractor.ExtractCatalogRewriteState(objects, trailer));
        }
        var revised = PdfDocument.Load(shared).Edited(copy => copy.Stamp.Watermark(settings));
        Assert.Equal(expected, Render(revised.ToBytes(), 2));
        var spans = PdfReadDocument.Open(revised.ToBytes()).Pages[1].GetTextSpans();
        Assert.Single(spans, span => span.Text == "PRIOR");
        Assert.Single(spans, span => span.Text == "UPDATED");
        Assert.True(revised.Render.Page(2).Succeeded);
        var map = PdfPageInteractionMap.Create(revised.ToBytes(), 2);
        Assert.Equal("UPDATED", string.Concat(map.TextRegions.Where(region => region.WatermarkId == settings.Id).Select(region => region.Text)));
        Assert.Contains("PRIOR", string.Concat(map.TextRegions.Where(region => region.WatermarkId is null).Select(region => region.Text)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepeatedRevisionDoesNotRetainSupersededWatermarkResources(bool image) {
        var settings = Options(image);
        var document = PdfDocument.Load(Source()).Edited(copy => copy.Stamp.Watermark(settings));
        int initialSize = document.ToBytes().Length;
        byte[] appearance = Render(document.ToBytes(), 2);
        for (int index = 0; index < 25; index++) document = document.Edited(copy => copy.Stamp.Watermark(settings));
        int revisedSize = document.ToBytes().Length;
        Assert.True(revisedSize < initialSize * 2, $"Repeated revisions grew from {initialSize} to {revisedSize} bytes.");
        Assert.Single(document.Stamp.ReadWatermarks());
        Assert.Equal(appearance, Render(document.ToBytes(), 2));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SavedWatermarkSettingsCanBeReadAndEditedWithoutOriginalOptions(bool image) {
        // Keep the background transparent so it cannot cover the watermark beneath the page content.
        byte[] source = Source(new PdfCreateOptions { BackgroundColor = null });
        var original = Options(image);
        original.X = null;
        original.Y = global::OfficeIMO.OfficeLength.Points(120);
        original.Width = global::OfficeIMO.OfficeLength.Inches(2.5);
        original.Height = global::OfficeIMO.OfficeLength.Millimeters(25.4);
        original.FontSize = global::OfficeIMO.OfficeLength.Inches(1D / 3D);
        original.BehindContent = true;
        var first = PdfDocument.Load(source).Edited(copy => copy.Stamp.Watermark(original));
        var (objects, _) = PdfSyntax.ParseObjects(first.ToBytes(), null);
        var watermarkStream = Assert.Single(objects.Values.Select(item => item.Value).OfType<PdfStream>(),
            stream => stream.Dictionary.Get<PdfStringObj>("OfficeIMOWatermarkId")?.Value == original.Id);
        var metadata = Assert.IsType<PdfDictionary>(PdfObjectLookup.Resolve(objects,
            watermarkStream.Dictionary.Items["OfficeIMOWatermarkSettings"]));
        Assert.Equal(1D, Assert.IsType<PdfNumber>(metadata.Items["Version"]).Value);
        Assert.Equal(180D, Assert.IsType<PdfNumber>(metadata.Items["Width"]).Value);
        Assert.Equal(72D, Assert.IsType<PdfNumber>(metadata.Items["Height"]).Value);
        Assert.Equal(24D, Assert.IsType<PdfNumber>(metadata.Items["FontSize"]).Value);
        Assert.Equal(120D, Assert.IsType<PdfNumber>(metadata.Items["Y"]).Value);
        Assert.False(metadata.Items.ContainsKey("X"));
        Assert.False(Render(source, 2).SequenceEqual(Render(first.ToBytes(), 2)));
        var reopened = PdfDocument.Load(first.ToBytes());
        var saved = Assert.Single(reopened.Stamp.ReadWatermarks());
        Assert.Equal(original.Id, saved.Id);
        Assert.Equal(original.Text, saved.Text);
        Assert.Equal(original.ImageBytes, saved.ImageBytes);
        Assert.Equal(original.X, saved.X);
        Assert.Equal(original.Y, saved.Y);
        Assert.Equal(original.Width, saved.Width);
        Assert.Equal(original.Height, saved.Height);
        Assert.Equal(original.FontSize, saved.FontSize);
        Assert.Equal(original.Font, saved.Font);
        Assert.Equal(original.Rotation, saved.Rotation);
        Assert.Equal(original.Opacity, saved.Opacity);
        Assert.Equal(original.Color, saved.Color);
        Assert.True(saved.BehindContent);
        Assert.Equal(new[] { 2 }, saved.TargetPages!.Resolve(2));
        saved.Width = global::OfficeIMO.OfficeLength.Points(100);
        saved.Y = global::OfficeIMO.OfficeLength.Points(145);
        saved.X = global::OfficeIMO.OfficeLength.Millimeters(3.175);
        var changed = reopened.Edited(copy => copy.Stamp.Watermark(saved));
        Assert.Single(changed.Stamp.ReadWatermarks());
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(100), changed.Stamp.ReadWatermarks()[0].Width);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(145), changed.Stamp.ReadWatermarks()[0].Y);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(9), changed.Stamp.ReadWatermarks()[0].X);
        Assert.False(Render(first.ToBytes(), 2).SequenceEqual(Render(changed.ToBytes(), 2)));
        string fixture = image ? "saved-image-watermark" : "saved-text-watermark";
        PdfDocumentRasterVisualBaselineTests.WriteReviewPdfArtifact(fixture + "-before", first.ToBytes());
        PdfDocumentRasterVisualBaselineTests.WriteReviewPdfArtifact(fixture + "-after", changed.ToBytes());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SavedBackgroundWatermarkEditsRemainCoveredByOpaquePageContent(bool image) {
        byte[] source = Source();
        var original = Options(image);
        original.BehindContent = true;
        byte[] first = PdfDocument.Load(source).Edited(copy => copy.Stamp.Watermark(original)).ToBytes();
        var reopened = PdfDocument.Load(first);
        var saved = Assert.Single(reopened.Stamp.ReadWatermarks());
        saved.Width = global::OfficeIMO.OfficeLength.Points(100);
        saved.Y = global::OfficeIMO.OfficeLength.Points(145);
        byte[] changed = reopened.Edited(copy => copy.Stamp.Watermark(saved)).ToBytes();
        var revised = Assert.Single(PdfDocument.Load(changed).Stamp.ReadWatermarks());

        Assert.Equal(original.Id, revised.Id);
        Assert.True(revised.BehindContent);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(100), revised.Width);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(145), revised.Y);
        Assert.Equal(Render(source, 2), Render(first, 2));
        Assert.Equal(Render(source, 2), Render(changed, 2));
    }

    [Fact]
    public void OptimizedImageWatermarkSettingsCanBeReadAndEdited() {
        byte[] image = CreateSolidBmp(64, 64);
        var settings = Options(false);
        settings.ImageBytes = image;
        byte[] watermarked = PdfDocument.Load(Source()).Edited(copy => copy.Stamp.Watermark(settings)).ToBytes();
        var optimization = PdfOptimizer.Optimize(watermarked, new PdfOptimizationOptions {
            Profile = PdfOptimizationProfile.Custom,
            MinStreamCompressionBytes = 0,
            KeepOriginalWhenNotSmaller = false
        });

        Assert.Contains(optimization.Actions, action => action.Kind == "CompressStream");
        var (objects, _) = PdfSyntax.ParseObjects(optimization.Bytes, null);
        var watermarkStream = Assert.Single(objects.Values.Select(item => item.Value).OfType<PdfStream>(),
            stream => stream.Dictionary.Items.ContainsKey("OfficeIMOWatermarkSettings"));
        var watermarkSettings = Assert.IsType<PdfDictionary>(PdfObjectLookup.Resolve(
            objects, watermarkStream.Dictionary.Items["OfficeIMOWatermarkSettings"]));
        var imageStream = Assert.IsType<PdfStream>(PdfObjectLookup.Resolve(objects, watermarkSettings.Items["Image"]));
        Assert.Equal("FlateDecode", Assert.IsType<PdfName>(imageStream.Dictionary.Items["Filter"]).Name);
        var saved = Assert.Single(PdfDocument.Load(optimization.Bytes).Stamp.ReadWatermarks());
        Assert.Equal(image, saved.ImageBytes);

        saved.X = global::OfficeIMO.OfficeLength.Points(135);
        var revised = PdfDocument.Load(optimization.Bytes).Edited(copy => copy.Stamp.Watermark(saved));
        var revisedSettings = Assert.Single(revised.Stamp.ReadWatermarks());
        Assert.Equal(image, revisedSettings.ImageBytes);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(135), revisedSettings.X);
    }

    [Fact]
    public void ReadingImageWatermarksHonorsAggregateDecodedStreamLimit() {
        byte[] image = CreateSolidBmp(64, 64);
        var first = Options(false);
        first.ImageBytes = image;
        var second = Options(false);
        second.ImageBytes = image;
        byte[] watermarked = PdfDocument.Load(Source()).Edited(copy => { copy.Stamp.Watermark(first); copy.Stamp.Watermark(second); }).ToBytes();

        var exception = Assert.Throws<OfficeLimitExceededException>(() => PdfDocument.Load(watermarked,
            new PdfLoadOptions {
                Limits = new PdfReadLimits {
                    MaxDecodedStreamBytes = image.Length + 1024,
                    MaxTotalDecodedStreamBytes = image.Length + 1024
                }
            }).Stamp.ReadWatermarks());

        Assert.Equal(nameof(PdfReadLimits.MaxTotalDecodedStreamBytes), exception.LimitName);
    }

    [Fact]
    public void ReadingWatermarksHonorsEncryptedDocumentCopyPermission() {
        var settings = Options(true);
        byte[] watermarked = PdfDocument.Load(Source()).Edited(copy => copy.Stamp.Watermark(settings)).ToBytes();
        var encryption = new PdfStandardEncryptionOptions("watermark-user") {
            OwnerPassword = "watermark-owner",
            AllowedPermissions = PdfStandardPermissions.None
        };
        byte[] encrypted = PdfSecurityEditor.Encrypt(watermarked, encryption).Pdf;

        var exception = Assert.Throws<PdfPermissionDeniedException>(() =>
            PdfDocument.Load(encrypted, new PdfLoadOptions { Password = "watermark-user" })
                .Stamp.ReadWatermarks());
        Assert.Equal(PdfStandardPermissions.CopyContents, exception.Permission);

        var ignored = PdfDocument.Load(encrypted, new PdfLoadOptions {
            Password = "watermark-user",
            PermissionPolicy = PdfPermissionPolicy.IgnoreRestrictions
        }).Stamp.ReadWatermarks();
        var ownerAuthorized = PdfDocument.Load(encrypted, new PdfLoadOptions {
            Password = "watermark-owner"
        }).Stamp.ReadWatermarks();

        Assert.Equal(settings.Id, Assert.Single(ignored).Id);
        Assert.Equal(settings.ImageBytes, Assert.Single(ownerAuthorized).ImageBytes);
    }

    [Fact]
    public void ReadingWatermarksRejectsCyclicContentsArrays() {
        const string content = "BT (SAFE) Tj ET";
        byte[] source = System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7", "1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj",
            "2 0 obj << /Type /Pages /Count 1 /Kids [3 0 R] >> endobj",
            "3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R >> endobj",
            "4 0 obj [5 0 R 4 0 R] endobj",
            $"5 0 obj << /Length {content.Length} >> stream", content, "endstream endobj",
            "trailer << /Root 1 0 R /Size 6 >>", "%%EOF"
        }));

        var exception = Assert.Throws<InvalidDataException>(() =>
            PdfDocument.Load(source).Stamp.ReadWatermarks());

        Assert.Contains("cyclic", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void ReadingWatermarksHonorsContentsArrayNestingLimit() {
        const string content = "BT (SAFE) Tj ET";
        byte[] source = System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7", "1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj",
            "2 0 obj << /Type /Pages /Count 1 /Kids [3 0 R] >> endobj",
            "3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R >> endobj",
            "4 0 obj [5 0 R] endobj", "5 0 obj [6 0 R] endobj",
            $"6 0 obj << /Length {content.Length} >> stream", content, "endstream endobj",
            "trailer << /Root 1 0 R /Size 7 >>", "%%EOF"
        }));

        var exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfDocument.Load(source, new PdfLoadOptions {
                Limits = new PdfReadLimits { MaxObjectNestingDepth = 2 }
            }).Stamp.ReadWatermarks());

        Assert.Equal(nameof(PdfReadLimits.MaxObjectNestingDepth), exception.LimitName);
    }

    [Fact]
    public void TextWatermarkCanBeRevisedToAnImageAndMovedBehindContent() {
        var settings = Options(false);
        settings.Text = "REPLACE ME";
        var first = PdfDocument.Load(Source()).Edited(copy => copy.Stamp.Watermark(settings));
        settings.ImageBytes = PdfPngTestImages.CreateRgbPng(20, 200, 30);
        settings.BehindContent = true;
        var revised = first.Edited(copy => copy.Stamp.Watermark(settings));
        Assert.DoesNotContain("REPLACE ME", revised.Read().Text);
        Assert.Contains("Original second page", revised.Read().Text);
        Assert.NotEmpty(revised.Read().Pages[1].Images);
        Assert.False(Render(first.ToBytes(), 2).SequenceEqual(Render(revised.ToBytes(), 2)));
    }

    [Fact]
    public void SameIdentifierRevisesWatermarkAfterSaveAndReopen() {
        var settings = Options(false);
        settings.Text = "FIRST";
        var first = PdfDocument.Load(Source()).Edited(copy => copy.Stamp.Watermark(settings));
        settings.Text = "REVISED";
        settings.Color = global::OfficeIMO.OfficeColor.FromRgb(20, 200, 40);
        var revised = PdfDocument.Load(first.ToBytes()).Edited(copy => copy.Stamp.Watermark(settings));
        string text = revised.Read().Text;
        Assert.DoesNotContain("FIRST", text);
        Assert.Contains("REVISED", text);
        Assert.Contains("Original second page", text);
        Assert.Single(PdfReadDocument.Open(revised.ToBytes()).Pages[1].GetTextSpans(), span => span.Text == "REVISED");
    }

    [Fact]
    public void RevisingPageSelectionRemovesOldTargetsAndPreservesOtherWatermarks() {
        var settings = Options(false);
        settings.Text = "MOVING";
        var first = PdfDocument.Load(Source()).Edited(copy => copy.Stamp.Watermark(settings));
        var other = Options(false);
        other.Text = "RETAINED";
        first = first.Edited(copy => copy.Stamp.Watermark(other));
        settings.TargetPages = OfficePageSelector.Parse("1");
        var revised = first.Edited(copy => copy.Stamp.Watermark(settings)).Read();
        Assert.Contains("MOVING", Text(revised.Pages[0]));
        Assert.DoesNotContain("MOVING", Text(revised.Pages[1]));
        Assert.Contains("RETAINED", Text(revised.Pages[1]));
    }

    [Fact]
    public void IdenticalRevisionPreservesAppearanceAndStackingWithLaterContent() {
        var settings = Options(false);
        settings.Text = "LOWER";
        var first = PdfDocument.Load(Source()).Edited(copy => copy.Stamp.Watermark(settings));
        var upper = Options(false);
        upper.Text = "UPPER";
        upper.Opacity = 1;
        upper.Color = global::OfficeIMO.OfficeColor.FromRgb(0, 0, 200);
        first = first.Edited(copy => copy.Stamp.Watermark(upper));
        var revised = first.Edited(copy => copy.Stamp.Watermark(settings));
        Assert.Equal(Render(first.ToBytes(), 2), Render(revised.ToBytes(), 2));
    }

    [Fact]
    public void TextWatermarkIsTransparentWithoutABorderAndUsesClockwiseRotation() {
        var source = PdfDocument.Load(Source());
        var options = Options(false);
        options.Rotation = 35;
        var output = source.Edited(copy => copy.Stamp.Watermark(options));
        Assert.Equal(source.Read().Pages[1].VectorPrimitiveCount, output.Read().Pages[1].VectorPrimitiveCount);
        var text = Assert.Single(PdfReadDocument.Open(output.ToBytes()).Pages[1].GetTextSpans(), span => span.Text == "REVIEW");
        Assert.Equal(-35, text.RotationDegrees, 2);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SelectedPageWatermarkPreservesSourceAndChangesOnlyItsTarget(bool image) {
        byte[] source = Source();
        var options = Options(image);
        byte[] output = PdfDocument.Load(source).Edited(copy => copy.Stamp.Watermark(options)).ToBytes();
        var result = PdfDocument.Load(output).Read();
        Assert.Equal(2, result.Pages.Count);
        Assert.Contains("Original first page", Text(result.Pages[0]));
        Assert.Contains("Original second page", Text(result.Pages[1]));
        Assert.Equal(Render(source, 1), Render(output, 1));
        Assert.False(Render(source, 2).SequenceEqual(Render(output, 2)));
        if (!image) Assert.Contains("REVIEW", Text(result.Pages[1]));
        Assert.DoesNotContain("REVIEW", Text(PdfDocument.Load(source).Read().Pages[1]));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ZeroOpacityRetainsTheOriginalAppearanceForTextAndImages(bool image) {
        byte[] source = Source();
        var options = Options(image);
        options.Opacity = 0D;
        byte[] output = PdfDocument.Load(source).Edited(copy => copy.Stamp.Watermark(options)).ToBytes();
        Assert.Equal(Render(source, 2), Render(output, 2));
    }

    [Fact]
    public void RotationAndColorChangeTheRenderedWatermark() {
        byte[] source = Source();
        var options = Options(false);
        options.Rotation = 0D;
        byte[] initial = PdfDocument.Load(source).Edited(copy => copy.Stamp.Watermark(options)).ToBytes();
        options.Rotation = 70D;
        options.Color = global::OfficeIMO.OfficeColor.FromRgb(0, 0, 240);
        byte[] changed = PdfDocument.Load(source).Edited(copy => copy.Stamp.Watermark(options)).ToBytes();
        Assert.False(Render(initial, 2).SequenceEqual(Render(changed, 2)));
    }

    private static PdfWatermarkOptions Options(bool image) => new() {
        Text = "REVIEW", ImageBytes = image ? PdfPngTestImages.CreateRgbPng(240, 20, 20) : null,
        X = global::OfficeIMO.OfficeLength.Points(100), Y = global::OfficeIMO.OfficeLength.Points(160), Width = global::OfficeIMO.OfficeLength.Points(160), Height = global::OfficeIMO.OfficeLength.Points(60), FontSize = global::OfficeIMO.OfficeLength.Points(24), Rotation = 35,
        Color = global::OfficeIMO.OfficeColor.FromRgb(240, 20, 20), Opacity = 0.5, TargetPages = OfficePageSelector.Parse("2")
    };

    private static byte[] Source(PdfCreateOptions? options = null) => PdfDocument.Create(document => {
        document.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(400), global::OfficeIMO.OfficeLength.Points(500)).Content(content => content.Paragraph("Original first page")));
        document.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(400), global::OfficeIMO.OfficeLength.Points(500)).Content(content => content.Paragraph("Original second page")));
    }, options).ToBytes();

    private static byte[] CreateSolidBmp(int width, int height) {
        int rowLength = ((width * 3 + 3) / 4) * 4;
        int imageLength = rowLength * height;
        byte[] bytes = new byte[54 + imageLength];
        bytes[0] = (byte)'B';
        bytes[1] = (byte)'M';
        WriteInt32(bytes, 2, bytes.Length);
        WriteInt32(bytes, 10, 54);
        WriteInt32(bytes, 14, 40);
        WriteInt32(bytes, 18, width);
        WriteInt32(bytes, 22, height);
        bytes[26] = 1;
        bytes[28] = 24;
        WriteInt32(bytes, 34, imageLength);
        return bytes;
    }

    private static void WriteInt32(byte[] bytes, int offset, int value) {
        bytes[offset] = (byte)value;
        bytes[offset + 1] = (byte)(value >> 8);
        bytes[offset + 2] = (byte)(value >> 16);
        bytes[offset + 3] = (byte)(value >> 24);
    }

    private static PdfDictionary? ResourceDictionary(PdfObject? value) => value switch {
        PdfStream stream => stream.Dictionary,
        PdfDictionary dictionary => dictionary,
        _ => null
    };

    private static byte[] Deflate(byte[] bytes) {
        using var output = new MemoryStream();
        using (var stream = new System.IO.Compression.DeflateStream(
                   output, System.IO.Compression.CompressionLevel.Optimal, leaveOpen: true)) {
            stream.Write(bytes, 0, bytes.Length);
        }
        return output.ToArray();
    }

    private static byte[] Render(byte[] source, int page) {
        var result = PdfDocument.Load(source).Render.Page(page, new PdfImageExportOptions { Scale = 0.75D });
        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Diagnostics));
        return Assert.IsType<byte[]>(result.Bytes);
    }

    private static string Text(PdfLogicalPage page) => string.Join(" ", page.TextBlocks.Select(block => block.Text));
}
