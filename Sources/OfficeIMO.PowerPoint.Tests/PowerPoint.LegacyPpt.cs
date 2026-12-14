using System.Text;
using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing.Binary;
using DocumentFormat.OpenXml.Packaging;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        private static string FixturePath => Path.Combine(AppContext.BaseDirectory,
            "Documents", "LegacyPptCorpus", "BasicPowerPoint.ppt");

        private static string PictureFixturePath => Path.Combine(AppContext.BaseDirectory,
            "Documents", "LegacyPptCorpus", "PicturePowerPoint.ppt");

        private static string CroppedPictureFixturePath => Path.Combine(AppContext.BaseDirectory,
            "Documents", "LegacyPptCorpus", "CroppedPicturePowerPoint.ppt");

        private static string PictureEffectsFixturePath => Path.Combine(AppContext.BaseDirectory,
            "Documents", "LegacyPptCorpus", "PictureEffectsPowerPoint.ppt");

        [Fact]
        public void LegacyProjectionReaderReadsShapesThroughTheOwnedPackage() {
            using var original = PowerPointDocument.Create();
            original.AddSlide().AddTextBox("Projection text");

            using var projection = PowerPointDocument.OpenLegacyPptProjectionReader(original.ToBytes());

            Assert.Equal("Projection text", Assert.Single(projection.Slides[0].TextBoxes).Text);
            Assert.Equal(DocumentAccessMode.ReadOnly, projection.AccessMode);
        }

        [Fact]
        public void LoadResult_ProjectsCapturedProjectionExceptionAsTypedFailure() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(FixturePath);
            using var failed = new LegacyPptLoadResult(
                document: null,
                legacy,
                new InvalidDataException("Projection failed."));

            OfficeDiagnostic diagnostic = Assert.Single(
                failed.Diagnostics,
                item => item.Code == "ppt-projection-failed");

            Assert.Equal(OfficeConversionLossKind.Failure, diagnostic.LossKind);
            Assert.True(failed.HasLoss);
            Assert.True(failed.HasImportErrors);
            Assert.ThrowsAny<OfficeConversionException>(failed.ThrowIfLoss);
            Assert.Throws<InvalidOperationException>(() => failed.EnsureNoImportErrors());
        }

        [Fact]
        public void SchemaDescendants_SkipExtensionMetadataLikeTypedSdkLookups() {
            // A blip in the picture and another inside extension metadata of the same picture.
            var picture = new P.Picture(new DocumentFormat.OpenXml.OpenXmlUnknownElement("p", "nvPicPr",
                    "http://schemas.openxmlformats.org/presentationml/2006/main"),
                new P.BlipFill(new A.Blip { Embed = "rId1" }),
                new P.ShapeProperties(new A.ExtensionList(new A.Extension(
                    new A.Blip { Embed = "rId2" }) { Uri = "{00000000-0000-0000-0000-000000000000}" })));
            OfficeIMO.OpenXml.Internal.OfficeXmlNode node = PowerPointPackageFixture.ReadNode(picture);

            OfficeIMO.OpenXml.Internal.OfficeXmlNode blip = Assert.Single(node.SchemaDescendants(LegacyPptXml.A, "blip"));
            Assert.Equal("rId1", blip.Attribute(LegacyPptXml.R, "embed"));
            Assert.Equal(2, node.EveryDescendant().Count(element => element.Is(LegacyPptXml.A, "blip")));
        }

        [Theory]
        [InlineData("urn:understood", "v", true)]
        [InlineData("urn:unsupported", "v", false)]
        [InlineData("urn:understood", "w", true)]
        public void Digest_ComparesCompatibilityPrefixesByTheirNamespace(string namespaceUri, string prefix, bool sameDigest) {
            static string DigestOf(string xml) {
                byte[] bytes = System.Text.Encoding.UTF8.GetBytes(xml);
                var tree = OfficeIMO.Core.Internal.OpenXml.OfficeXmlTree.Parse(bytes, bytes.Length,
                    new OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Table());
                return LegacyPptXml.Digest(new OfficeIMO.OpenXml.Internal.OfficeXmlNode(tree, tree.Root));
            }
            const string Template = "<p:sp xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" "
                + "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:{0}=\"{1}\">"
                + "<mc:AlternateContent><mc:Choice Requires=\"{0}\"><p:txBody/></mc:Choice><mc:Fallback/></mc:AlternateContent></p:sp>";

            string original = DigestOf(string.Format(System.Globalization.CultureInfo.InvariantCulture, Template, "v", "urn:understood"));
            string changed = DigestOf(string.Format(System.Globalization.CultureInfo.InvariantCulture, Template, prefix, namespaceUri));

            Assert.Equal(sameDigest, original == changed);
        }

        [Fact]
        public void ScalarAttributes_IgnoreSurroundingXmlWhitespace() {
            Assert.False(OfficeXmlViewValues.ParseBoolean(" false\n"));
            Assert.Equal(42, OfficeXmlViewValues.ParseInt32("\t42 "));
            Assert.Equal(7U, OfficeXmlViewValues.ParseUInt32(" 7"));
            Assert.Equal(-5L, OfficeXmlViewValues.ParseInt64("-5 "));
            Assert.Null(OfficeXmlViewValues.ParseInt32("4 2"));
        }

        [Theory]
        [InlineData(" xml:space=\"preserve\"", false)]
        [InlineData("", true)]
        public void Digest_KeepsWhitespaceWhereXmlSpaceIsPreserve(string space, bool sameDigest) {
            static string DigestOf(string xml) {
                byte[] bytes = System.Text.Encoding.UTF8.GetBytes(xml);
                var tree = OfficeIMO.Core.Internal.OpenXml.OfficeXmlTree.Parse(bytes, bytes.Length,
                    new OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Table());
                return LegacyPptXml.Digest(new OfficeIMO.OpenXml.Internal.OfficeXmlNode(tree, tree.Root));
            }

            string withSpace = DigestOf("<v:root xmlns:v=\"urn:test\"" + space + "><v:data><v:item/> </v:data></v:root>");
            string withoutSpace = DigestOf("<v:root xmlns:v=\"urn:test\"" + space + "><v:data><v:item/></v:data></v:root>");

            Assert.Equal(sameDigest, withSpace == withoutSpace);
        }

        [Fact]
        public void Digest_TreatsNonBreakingSpaceBesideElementsAsText() {
            static string DigestOf(string xml) {
                byte[] bytes = System.Text.Encoding.UTF8.GetBytes(xml);
                var tree = OfficeIMO.Core.Internal.OpenXml.OfficeXmlTree.Parse(bytes, bytes.Length,
                    new OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Table());
                return LegacyPptXml.Digest(new OfficeIMO.OpenXml.Internal.OfficeXmlNode(tree, tree.Root));
            }

            Assert.NotEqual(DigestOf("<v:root xmlns:v=\"urn:test\"><v:item/>&#160;</v:root>"),
                DigestOf("<v:root xmlns:v=\"urn:test\"><v:item/></v:root>"));
        }

        [Fact]
        public void Preflight_CountsCharactersAgainstTheConfiguredPartLimit() {
            byte[] pptx;
            using (PowerPointDocument created = PowerPointDocument.Create()) {
                // 100,000 characters: within the limit, but about 300,000 bytes in UTF-8.
                created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox(new string('\u65E5', 100_000));
                pptx = created.ToBytes();
            }
            using PowerPointDocument loaded = PowerPointDocument.Load(new MemoryStream(pptx), new PowerPointLoadOptions {
                PackageOptions = new OfficeIMO.OfficeOpenXmlPackageOptions { MaxCharactersInPart = 200_000 }
            });

            PptWritePreflightReport preflight = loaded.AnalyzeLegacyPptWrite();

            Assert.DoesNotContain(preflight.Findings, finding => finding.Description.Contains("characters", StringComparison.Ordinal));
        }

        [Theory]
        [InlineData("utf-32BE")]
        [InlineData("utf-32")]
        public void Preflight_CountsUtf32PartsByCharacter(string encodingName) {
            // A slide stored as UTF-32 takes four bytes a character; its character count is what the limit applies to.
            System.Text.Encoding encoding = System.Text.Encoding.GetEncoding(encodingName);
            byte[] pptx;
            using (PowerPointDocument created = PowerPointDocument.Create()) {
                created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox(new string('x', 60_000));
                pptx = created.ToBytes();
            }
            using (var stream = new MemoryStream()) {
                stream.Write(pptx, 0, pptx.Length);
                using (var package = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(stream, true)) {
                    DocumentFormat.OpenXml.Packaging.SlidePart slidePart = package.PresentationPart!.SlideParts.First();
                    string xml;
                    using (var reader = new StreamReader(slidePart.GetStream())) xml = reader.ReadToEnd();
                    xml = System.Text.RegularExpressions.Regex.Replace(xml, "encoding=\"[^\"]*\"", "encoding=\"" + encodingName + "\"");
                    byte[] encoded = encoding.GetPreamble().Concat(encoding.GetBytes(xml)).ToArray();
                    using Stream target = slidePart.GetStream(FileMode.Create, FileAccess.Write);
                    target.Write(encoded, 0, encoded.Length);
                }
                pptx = stream.ToArray();
            }
            using PowerPointDocument loaded = PowerPointDocument.Load(new MemoryStream(pptx), new PowerPointLoadOptions {
                PackageOptions = new OfficeIMO.OfficeOpenXmlPackageOptions { MaxCharactersInPart = 200_000 }
            });

            PptWritePreflightReport preflight = loaded.AnalyzeLegacyPptWrite();

            Assert.DoesNotContain(preflight.Findings, finding => finding.Description.Contains("characters", StringComparison.Ordinal));
        }

        [Theory]
        [InlineData("application/xml")]
        [InlineData("application/vnd.example.payload+xml")]
        [InlineData("application/vnd.openxmlformats-officedocument.drawingml.chart+xml")]
        public void Preflight_ReportsOversizedCustomXmlWithoutReadingIt(string contentType) {
            byte[] pptx;
            using (PowerPointDocument created = PowerPointDocument.Create()) {
                created.AddSlide(PowerPointSlideLayoutType.Blank);
                pptx = created.ToBytes();
            }
            using (var stream = new MemoryStream()) {
                stream.Write(pptx, 0, pptx.Length);
                using (var package = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(stream, true)) {
                    DocumentFormat.OpenXml.Packaging.CustomXmlPart custom = package.PresentationPart!
                        .AddCustomXmlPart(contentType);
                    using var payload = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(
                        "<root>" + new string('x', 510_000) + "</root>"));
                    custom.FeedData(payload);
                }
                pptx = stream.ToArray();
            }
            using PowerPointDocument loaded = PowerPointDocument.Load(new MemoryStream(pptx), new PowerPointLoadOptions {
                PackageOptions = new OfficeIMO.OfficeOpenXmlPackageOptions { MaxCharactersInPart = 500_000 }
            });

            PptWritePreflightReport preflight = loaded.AnalyzeLegacyPptWrite();

            Assert.Contains(preflight.Findings, finding => finding.Code == "ppt-write-custom-xml");
        }

        [Fact]
        public void NeutralReader_DecodesRealBinaryPresentation() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(FixturePath);

            LegacyPptSlide slide = Assert.Single(legacy.Slides);
            Assert.Equal(7680, legacy.SlideWidth);
            Assert.Equal(4320, legacy.SlideHeight);
            Assert.Equal(11, legacy.Masters.Count);
            Assert.All(legacy.Masters, master => Assert.True(master.IsMainMaster));
            Assert.Equal(legacy.Masters[0].MasterId, slide.MasterId);
            Assert.Contains(legacy.Masters[0].Shapes,
                shape => shape.PlaceholderKind == LegacyPptPlaceholderKind.MasterTitle);
            LegacyPptColorScheme masterScheme = Assert.IsType<LegacyPptColorScheme>(
                legacy.Masters[0].ColorScheme);
            Assert.Equal("FFFFFF", masterScheme.Background);
            Assert.Equal("000000", masterScheme.Text);
            Assert.Equal("3333CC", masterScheme.Accent1);
            Assert.True(slide.FollowsMasterObjects);
            Assert.True(slide.FollowsMasterColorScheme);
            Assert.True(slide.FollowsMasterBackground);
            Assert.Equal(LegacyPptSlideLayoutType.TitleSlide, slide.Layout);
            Assert.Equal(new[] {
                LegacyPptPlaceholderKind.Title,
                LegacyPptPlaceholderKind.Subtitle,
                LegacyPptPlaceholderKind.None,
                LegacyPptPlaceholderKind.None,
                LegacyPptPlaceholderKind.None,
                LegacyPptPlaceholderKind.None,
                LegacyPptPlaceholderKind.None,
                LegacyPptPlaceholderKind.None
            }, slide.LayoutPlaceholderTypes);
            Assert.NotNull(slide.ColorScheme);
            Assert.Equal(3, slide.Shapes.Count(shape => shape.Kind == LegacyPptShapeKind.TextBox));
            LegacyPptShape title = Assert.Single(slide.Shapes,
                shape => shape.Text == "OfficeIMO PowerPoint Basics");
            LegacyPptPlaceholder titlePlaceholder = Assert.IsType<LegacyPptPlaceholder>(
                title.Placeholder);
            Assert.Equal(0, titlePlaceholder.Position);
            Assert.Equal(LegacyPptPlaceholderSize.Full, titlePlaceholder.Size);
            Assert.False(title.Style.FillEnabled);
            Assert.False(title.Style.LineEnabled);
            Assert.Equal("3465A4", title.LineColor);
            Assert.Contains(title.Style.Properties, property => property.PropertyName == "lineColor");
            Assert.Contains(slide.Shapes, shape => shape.PlaceholderKind == LegacyPptPlaceholderKind.Title);
            Assert.Equal(8, legacy.Masters[0].TextMasterStyles.Count);
            Assert.All(legacy.Masters[0].TextMasterStyles, style => Assert.False(style.IsTruncated));
            LegacyPptTextMasterStyle bodyStyle = Assert.Single(legacy.Masters[0].TextMasterStyles,
                style => style.TextType == LegacyPptTextType.Body);
            Assert.Equal(5, bodyStyle.Levels.Count);
            Assert.Equal((short)216, bodyStyle.Levels[0].ParagraphProperties.LeftMargin);
            Assert.Equal((short)18, bodyStyle.Levels[0].CharacterProperties.FontSizePoints);
            Assert.NotNull(bodyStyle.Levels[0].CharacterProperties.Typeface);
            LegacyPptTextRuler titleRuler = Assert.IsType<LegacyPptTextRuler>(title.TextBody.Ruler);
            Assert.Equal(LegacyPptTextType.Title, title.TextBody.TextType);
            Assert.Equal(12, titleRuler.TabStops.Count);
            Assert.Equal((short)576, titleRuler.TabStops[0].Position);
            Assert.Equal(LegacyPptTabAlignment.Left, titleRuler.TabStops[0].Alignment);
            Assert.False(title.TextBody.IsRulerTruncated);
            LegacyPptImportReport report = legacy.CreateImportReport();
            Assert.Equal(3, report.TextRulerCount);
            Assert.Equal(88, report.MasterTextStyleCount);
            Assert.Equal(440, report.MasterTextStyleLevelCount);
            Assert.Equal(1, report.DistinctSlideLayoutCount);
            Assert.True(report.PlaceholderShapeCount >= 4);
            Assert.True(report.HasConversionLoss);
            Assert.DoesNotContain(legacy.Diagnostics,
                diagnostic => diagnostic.Code == "PPT-TEXT-MASTER-STYLE-PRESERVE-ONLY"
                    || diagnostic.Code == "ppt-text-master-style-truncated"
                    || diagnostic.Code == "ppt-text-master-style-partial");
            Assert.NotEmpty(legacy.Package.UserEdits);
            Assert.NotEmpty(legacy.Package.PersistObjects);
            Assert.True(legacy.CreateImportReport().CompoundStreamCount >= 2);
        }

        [Fact]
        public void ImportReport_ExposesTypedLossAndStrictAcceptance() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(FixturePath);
            LegacyPptImportReport report = legacy.CreateImportReport();
            OfficeConversionReport commonReport = report;

            Assert.Equal(report.HasConversionLoss, commonReport.HasLoss);
            Assert.Equal(
                legacy.Diagnostics.Count(diagnostic =>
                    diagnostic.Severity != PptDiagnosticSeverity.Information)
                    + (report.UnsupportedShapeCount > 0 ? 1 : 0),
                commonReport.Diagnostics.Count(diagnostic =>
                    diagnostic.LossKind != OfficeConversionLossKind.None));
            Assert.All(commonReport.Diagnostics.Where(diagnostic =>
                    diagnostic.Code == "ppt-unsupported-shapes"),
                diagnostic => Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind));
            Assert.ThrowsAny<OfficeConversionException>(commonReport.ThrowIfLoss);
        }

        [Fact]
        public void NeutralReader_DecodesDelayedPngPictureStoreAndFrameReference() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(PictureFixturePath);

            OfficeArtBlipStoreEntry entry = Assert.Single(legacy.BlipStoreEntries);
            Assert.Equal(OfficeArtBlipStorage.Delayed, entry.Storage);
            Assert.Equal(OfficeArtBlipType.Png, entry.RecordInstanceBlipType);
            Assert.Equal("OfficeArtBlipPNG", entry.BlipRecordTypeName);
            Assert.Equal("image/png", entry.ContentType);
            Assert.Equal(21283U, entry.BlipPayloadLength);
            Assert.Equal(21283, entry.BlipPayloadAvailableLength);
            Assert.Equal("E715CBA6CDBDDB873B50FB2B8ACBEC0CF72D4DD74468440B2B95B921FD99DD51",
                entry.BlipPayloadSha256);
            Assert.Equal(21266, entry.ImageBytes.Length);
            Assert.Equal(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A },
                entry.ImageBytes.Take(8));

            LegacyPptShape picture = Assert.Single(Assert.Single(legacy.Slides).Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Picture);
            Assert.Equal(75, picture.OfficeArtShapeType);
            Assert.Equal(1, picture.PictureStoreIndex);
            Assert.Same(entry, picture.Picture);
            Assert.Equal(new LegacyPptBounds(576, 576, 1728, 403), picture.Bounds);
            LegacyPptImportReport report = legacy.CreateImportReport();
            Assert.Equal(1, report.PictureShapeCount);
            Assert.Equal(1, report.BlipStoreEntryCount);
            Assert.Equal(1, report.ImportableBlipCount);
            Assert.DoesNotContain(legacy.Diagnostics, diagnostic =>
                diagnostic.Code == "ppt-picture-blip-missing"
                || diagnostic.Code == "ppt-picture-blip-truncated"
                || diagnostic.Code == "ppt-picture-format-unsupported");
        }

        [Fact]
        public void NormalLoad_ProjectsBinaryPictureIntoValidEditablePptxModel() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(PictureFixturePath);
            byte[] expected = Assert.Single(legacy.BlipStoreEntries).ImageBytes;

            using PowerPointDocument presentation = PowerPointDocument.Load(PictureFixturePath);

            PowerPointSlide slide = Assert.Single(presentation.Slides);
            PowerPointImage picture = Assert.Single(slide.Images);
            Assert.Equal("image/png", picture.ContentType);
            Assert.Equal(expected, picture.GetImageBytes());
            LegacyPptShape sourcePicture = Assert.Single(legacy.Slides[0].Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Picture);
            AssertLegacyPictureBounds(sourcePicture, picture);
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Single(savedPart.ImageParts));
            Assert.Empty(presentation.ValidateWithSchema());

            using MemoryStream pptx = new System.IO.MemoryStream(presentation.ToBytes());
            using PowerPointDocument reopened = PowerPointDocument.Load(pptx);
            Assert.Equal(expected, Assert.Single(reopened.Slides[0].Images).GetImageBytes());
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void NeutralReader_DecodesSignedPictureCropFractions() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(CroppedPictureFixturePath);
            LegacyPptShape[] pictures = Assert.Single(legacy.Slides).Shapes
                .Where(shape => shape.Kind == LegacyPptShapeKind.Picture)
                .OrderBy(shape => shape.Bounds.Left)
                .ToArray();

            Assert.Equal(2, pictures.Length);
            OfficeArtPictureProperties positive = pictures[0].PictureProperties;
            Assert.Equal(16379, positive.CropFromTopRaw);
            Assert.Equal(8189, positive.CropFromBottomRaw);
            Assert.Equal(8192, positive.CropFromLeftRaw);
            Assert.Equal(4093, positive.CropFromRightRaw);
            OfficeArtPictureProperties negative = pictures[1].PictureProperties;
            Assert.Equal(-4094, negative.CropFromTopRaw);
            Assert.Equal(-8192, negative.CropFromLeftRaw);
            Assert.True(negative.HasCrop);
        }

        [Fact]
        public void NeutralReader_DecodesPictureEffectProperties() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(PictureEffectsFixturePath);
            LegacyPptShape[] pictures = Assert.Single(legacy.Slides).Shapes
                .Where(shape => shape.Kind == LegacyPptShapeKind.Picture)
                .OrderBy(shape => shape.Bounds.Top)
                .ThenBy(shape => shape.Bounds.Left)
                .ToArray();

            Assert.Equal(6, pictures.Length);
            Assert.Equal(8175, pictures[0].PictureProperties.BrightnessRaw);
            Assert.Equal(45875, pictures[1].PictureProperties.ContrastRaw);
            Assert.Equal(109226, pictures[2].PictureProperties.ContrastRaw);
            Assert.True(pictures[3].PictureProperties.Grayscale);
            Assert.Null(pictures[3].PictureProperties.BiLevel);
            Assert.True(pictures[4].PictureProperties.Grayscale);
            Assert.True(pictures[4].PictureProperties.BiLevel);
            Assert.False(pictures[5].PictureProperties.HasPictureEffect);
        }

        [Fact]
        public void NormalLoad_ProjectsNativePictureEffectsAndPreservesBinaryExactly() {
            using PowerPointDocument presentation = PowerPointDocument.Load(
                PictureEffectsFixturePath);
            P.Picture[] pictures = Assert.Single(presentation.Slides).Images
                .OrderBy(picture => picture.Top)
                .ThenBy(picture => picture.Left)
                .Select(picture => new P.Picture(Encoding.UTF8.GetString(picture.XmlElement.OuterXml())))
                .ToArray();

            Assert.Equal(24948, pictures[0].BlipFill!.Blip!
                .GetFirstChild<A.LuminanceEffect>()!.Brightness!.Value);
            Assert.Equal(-30000, pictures[1].BlipFill!.Blip!
                .GetFirstChild<A.LuminanceEffect>()!.Contrast!.Value);
            Assert.Equal(40000, pictures[2].BlipFill!.Blip!
                .GetFirstChild<A.LuminanceEffect>()!.Contrast!.Value);
            Assert.NotNull(pictures[3].BlipFill!.Blip!.GetFirstChild<A.Grayscale>());
            Assert.Null(pictures[3].BlipFill!.Blip!.GetFirstChild<A.BiLevel>());
            Assert.Equal(50000, pictures[4].BlipFill!.Blip!
                .GetFirstChild<A.BiLevel>()!.Threshold!.Value);
            Assert.Null(pictures[4].BlipFill!.Blip!.GetFirstChild<A.Grayscale>());
            Assert.Empty(presentation.ValidateWithSchema());
            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            Assert.Equal(File.ReadAllBytes(PictureEffectsFixturePath),
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ImportedPictureEffectEdit_UsesIncrementalFoptRewrite() {
            LegacyPptDocument original = LegacyPptDocument.Load(
                PictureEffectsFixturePath);
            byte[] picturesStream = original.Package.CopyCompoundStreams()[
                "Pictures"];
            using PowerPointDocument presentation = PowerPointDocument.Load(
                PictureEffectsFixturePath);
            PowerPointImage picture = presentation.Slides[0].Images
                .OrderBy(item => item.Top.ToEmus())
                .ThenBy(item => item.Left.ToEmus())
                .First();
            picture.LuminanceBrightness = 10;

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptShape savedPicture = Assert.Single(saved.Slides).Shapes
                .Where(shape => shape.Kind == LegacyPptShapeKind.Picture)
                .OrderBy(shape => shape.Bounds.Top)
                .ThenBy(shape => shape.Bounds.Left)
                .First();
            Assert.Equal(3277, savedPicture.PictureProperties.BrightnessRaw);
            Assert.Equal(picturesStream,
                saved.Package.CopyCompoundStreams()["Pictures"]);
        }

        [Fact]
        public void NormalLoad_ProjectsSignedPictureCropAndPreservesBinaryExactly() {
            LegacyPptDocument source = LegacyPptDocument.Load(CroppedPictureFixturePath);
            using PowerPointDocument presentation = PowerPointDocument.Load(
                CroppedPictureFixturePath);
            PowerPointImage[] pictures = Assert.Single(presentation.Slides).Images
                .OrderBy(picture => picture.Left)
                .ToArray();

            Assert.Equal(2, pictures.Length);
            LegacyPptShape[] sourcePictures = source.Slides[0].Shapes
                .Where(shape => shape.Kind == LegacyPptShapeKind.Picture)
                .OrderBy(shape => shape.Bounds.Left).ToArray();
            for (int index = 0; index < pictures.Length; index++)
                AssertLegacyPictureBounds(sourcePictures[index], pictures[index]);
            Assert.Equal(0.125D, pictures[0].CropLeftRatio, 5);
            Assert.Equal(0.24992D, pictures[0].CropTopRatio, 5);
            Assert.Equal(0.06245D, pictures[0].CropRightRatio, 5);
            Assert.Equal(0.12495D, pictures[0].CropBottomRatio, 5);
            P.Picture negative = new P.Picture(Encoding.UTF8.GetString(pictures[1].XmlElement.OuterXml()));
            Assert.Equal(-12500, negative.BlipFill!.SourceRectangle!.Left!.Value);
            Assert.Equal(-6247, negative.BlipFill.SourceRectangle.Top!.Value);
            Assert.Empty(presentation.ValidateWithSchema());
            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            Assert.Equal(File.ReadAllBytes(CroppedPictureFixturePath),
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        private static void AssertLegacyPictureBounds(LegacyPptShape source, PowerPointImage target) {
            Assert.Equal(source.Bounds.Left / 8D, target.Left.ToPoints(), 3);
            Assert.Equal(source.Bounds.Top / 8D, target.Top.ToPoints(), 3);
            Assert.Equal(source.Bounds.Width / 8D, target.Width.ToPoints(), 3);
            Assert.Equal(source.Bounds.Height / 8D, target.Height.ToPoints(), 3);
        }

        [Fact]
        public void ImportedPictureCropEdit_UsesIncrementalFoptRewrite() {
            LegacyPptDocument original = LegacyPptDocument.Load(
                CroppedPictureFixturePath);
            byte[] picturesStream = original.Package.CopyCompoundStreams()[
                "Pictures"];
            using PowerPointDocument presentation = PowerPointDocument.Load(
                CroppedPictureFixturePath);
            PowerPointImage picture = presentation.Slides[0].Images.OrderBy(item => item.Left.ToEmus()).First();

            picture.Crop(10D, 20D, 5D, 10D);

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptShape savedPicture = Assert.Single(saved.Slides).Shapes
                .Where(shape => shape.Kind == LegacyPptShapeKind.Picture)
                .OrderBy(shape => shape.Bounds.Left)
                .First();
            Assert.Equal(6554, savedPicture.PictureProperties.CropFromLeftRaw);
            Assert.Equal(13107, savedPicture.PictureProperties.CropFromTopRaw);
            Assert.Equal(3277, savedPicture.PictureProperties.CropFromRightRaw);
            Assert.Equal(6554, savedPicture.PictureProperties.CropFromBottomRaw);
            Assert.Equal(picturesStream,
                saved.Package.CopyCompoundStreams()["Pictures"]);
        }

        [Fact]
        public void ImportedNegativeCropSurvivesPictureEffectEdit() {
            using PowerPointDocument presentation = PowerPointDocument
                .Load(CroppedPictureFixturePath);
            PowerPointImage picture = presentation.Slides[0].Images
                .OrderBy(item => item.Left.ToEmus())
                .Last();
            picture.GrayScale = true;

            PptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptShape savedPicture = Assert.Single(saved.Slides).Shapes
                .Where(shape => shape.Kind == LegacyPptShapeKind.Picture)
                .OrderBy(shape => shape.Bounds.Left)
                .Last();
            Assert.Equal(-8192,
                savedPicture.PictureProperties.CropFromLeftRaw);
            Assert.Equal(-4094,
                savedPicture.PictureProperties.CropFromTopRaw);
            Assert.True(savedPicture.PictureProperties.Grayscale);
        }

        [Fact]
        public void UnmodifiedPictureBinarySave_PreservesOriginalPackageExactly() {
            byte[] source = File.ReadAllBytes(PictureFixturePath);
            using PowerPointDocument presentation = PowerPointDocument.Load(PictureFixturePath);

            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            Assert.Equal(source, presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ImportedPictureGeometryEdit_UsesIncrementalAnchorRewriteAndPreservesImageStream() {
            LegacyPptDocument original = LegacyPptDocument.Load(PictureFixturePath);
            LegacyPptShape sourcePicture = Assert.Single(original.Slides[0].Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Picture);
            byte[] picturesStream = original.Package.CopyCompoundStreams()["Pictures"];

            using PowerPointDocument presentation = PowerPointDocument.Load(PictureFixturePath);
            PowerPointImage picture = Assert.Single(presentation.Slides[0].Images);
            picture.Left+= OfficeIMO.OfficeLength.Emus(15875);
            picture.Width+= OfficeIMO.OfficeLength.Emus(3175);

            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptShape savedPicture = Assert.Single(saved.Slides[0].Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Picture);
            Assert.Equal(sourcePicture.Bounds.Left + 10, savedPicture.Bounds.Left);
            Assert.Equal(sourcePicture.Bounds.Width + 2, savedPicture.Bounds.Width);
            Assert.Equal(picturesStream, saved.Package.CopyCompoundStreams()["Pictures"]);
            Assert.Equal(original.BlipStoreEntries[0].ImageBytes, saved.BlipStoreEntries[0].ImageBytes);
        }

        [Fact]
        public void ImportedPictureImageReplacement_RemainsLossBlocked() {
            using PowerPointDocument presentation = PowerPointDocument.Load(PictureFixturePath);
            PowerPointImage picture = Assert.Single(presentation.Slides[0].Images);
            using var replacement = new MemoryStream(picture.GetImageBytes(), writable: false);

            picture.UpdateImage(replacement, OfficeIMO.Drawing.OfficeImageFormat.Png);

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding => finding.Code == "ppt-write-import-loss");
            Assert.Throws<OfficeConversionException>(() => presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void UnmodifiedBinarySave_PreservesTheOriginalPackageExactly() {
            byte[] source = File.ReadAllBytes(FixturePath);
            using PowerPointDocument presentation = PowerPointDocument.Load(FixturePath);

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            byte[] saved = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });

            Assert.True(preflight.CanWrite);
            Assert.Equal(source, saved);
        }

        [Fact]
        public void BinaryPreservationFingerprint_DetectsCorePropertyChanges() {
            using PowerPointDocument presentation = PowerPointDocument.Load(FixturePath);
            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);

            presentation.Properties.Title = "Changed title";

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings,
                finding => finding.Code == "ppt-write-import-loss");
        }

        [Fact]
        public void ImportedBinaryGeometryEdit_AppendsIncrementalEditAndPreservesOpaqueStreams() {
            LegacyPptDocument original = LegacyPptDocument.Load(FixturePath);
            LegacyPptShape originalTitle = original.Slides[0].Shapes.Single(shape =>
                shape.Text == "OfficeIMO PowerPoint Basics");
            IReadOnlyDictionary<string, byte[]> originalStreams = original.Package.CopyCompoundStreams();

            using PowerPointDocument presentation = PowerPointDocument.Load(FixturePath);
            PowerPointTextBox title = presentation.Slides[0].TextBoxes.Single(textBox =>
                textBox.Text == "OfficeIMO PowerPoint Basics");
            title.Left+= OfficeIMO.OfficeLength.Emus(15875);
            title.Width+= OfficeIMO.OfficeLength.Emus(3175);

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite);
            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });

            LegacyPptDocument saved = LegacyPptDocument.Load(bytes);
            LegacyPptShape savedTitle = saved.Slides[0].Shapes.Single(shape =>
                shape.Text == "OfficeIMO PowerPoint Basics");
            Assert.Equal(originalTitle.Bounds.Left + 10, savedTitle.Bounds.Left);
            Assert.Equal(originalTitle.Bounds.Width + 2, savedTitle.Bounds.Width);
            Assert.Equal(original.Package.UserEdits.Count + 1, saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0, original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            IReadOnlyDictionary<string, byte[]> savedStreams = saved.Package.CopyCompoundStreams();
            Assert.Equal(originalStreams.Keys.OrderBy(value => value), savedStreams.Keys.OrderBy(value => value));
            foreach (KeyValuePair<string, byte[]> stream in originalStreams) {
                if (stream.Key.Equals("PowerPoint Document", StringComparison.OrdinalIgnoreCase)
                    || stream.Key.Equals("Current User", StringComparison.OrdinalIgnoreCase)) continue;
                Assert.Equal(stream.Value, savedStreams[stream.Key]);
            }
        }

        [Fact]
        public void ImportedRichBinaryText_SameLengthEditPreservesFormattingRecords() {
            const string originalText = "OfficeIMO PowerPoint Basics";
            const string replacementText = "OfficeIMO BinaryDeck Basics";
            Assert.Equal(originalText.Length, replacementText.Length);

            using PowerPointDocument presentation = PowerPointDocument.Load(FixturePath);
            PowerPointTextBox title = presentation.Slides[0].TextBoxes.Single(textBox =>
                textBox.Text == originalText);
            title.Text = replacementText;

            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });

            LegacyPptDocument saved = LegacyPptDocument.Load(bytes);
            Assert.Contains(saved.Slides[0].Shapes, shape => shape.Text == replacementText);
            Assert.DoesNotContain(saved.Diagnostics, diagnostic =>
                diagnostic.Code == "PPT-TEXT-MASTER-STYLE-PRESERVE-ONLY"
                    || diagnostic.Code == "ppt-text-master-style-truncated"
                    || diagnostic.Code == "ppt-text-master-style-partial");
        }

        [Fact]
        public void ImportedRichBinaryText_LengthChangingEditUsesIncrementalSave() {
            LegacyPptDocument original = LegacyPptDocument.Load(
                FixturePath);
            using PowerPointDocument presentation = PowerPointDocument.Load(FixturePath);
            PowerPointTextBox title = presentation.Slides[0].TextBoxes.Single(textBox =>
                textBox.Text == "OfficeIMO PowerPoint Basics");
            title.Text += "!";

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            Assert.Contains(saved.Slides[0].Shapes,
                shape => shape.Text == "OfficeIMO PowerPoint Basics!");
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        [Fact]
        public void ImportedPlainBinaryText_ArbitraryLengthEditUsesIncrementalSave() {
            byte[] source;
            using (PowerPointDocument created = PowerPointDocument.Create()) {
                created.AddSlide(PowerPointSlideLayoutType.Blank)
                    .AddTextBox("Short text",global::OfficeIMO.OfficeLength.Emus(100000),global::OfficeIMO.OfficeLength.Emus(100000),global::OfficeIMO.OfficeLength.Emus(3000000),global::OfficeIMO.OfficeLength.Emus(600000));
                source = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            using var input = new MemoryStream(source);
            using PowerPointDocument presentation = PowerPointDocument.Load(input);
            presentation.Slides[0].TextBoxes.Single().Text = "A substantially longer binary text value";

            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            byte[] savedBytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            Assert.Contains(saved.Slides[0].Shapes,
                shape => shape.Text == "A substantially longer binary text value");
            Assert.Equal(2, saved.Package.UserEdits.Count);
        }

        [Fact]
        public void NormalLoad_RoutesPptAndProjectsEditablePptxModel() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(FixturePath);
            using PowerPointDocument presentation = PowerPointDocument.Load(FixturePath);

            Assert.Equal(PowerPointFileFormat.Ppt, presentation.SourceFormat);
            Assert.Equal(FixturePath, presentation.SourcePath);
            Assert.Single(presentation.LegacyPptProjectionMap!.Slides);
            Assert.Equal(3, presentation.LegacyPptProjectionMap.Slides[0].Shapes.Count);
            Assert.Equal(legacy.Slides[0].MasterId,
                presentation.LegacyPptProjectionMap.Slides[0].MasterId);
            using var package = PowerPointPackageFixture.Open(presentation);
            Assert.Equal(legacy.Masters.Count(master => master.IsMainMaster),
                package.PresentationPart!.SlideMasterParts.Count());
            Assert.Empty(presentation.ValidateWithSchema());
            PowerPointSlide slide = Assert.Single(presentation.Slides);
            Assert.Equal("FFFFFF", presentation.GetThemeColor(PowerPointThemeColor.Light1));
            Assert.Equal("000000", presentation.GetThemeColor(PowerPointThemeColor.Dark1));
            Assert.Equal("3333CC", presentation.GetThemeColor(PowerPointThemeColor.Accent1));
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Null(savedPart.ThemeOverridePart));
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Equal(P.SlideLayoutValues.Title,
                    savedPart.SlideLayoutPart!.SlideLayout!.Type!.Value));
            PowerPointLayoutPlaceholderInfo[] layoutPlaceholders = slide.GetLayoutPlaceholders()
                .OrderBy(placeholder => placeholder.PlaceholderIndex)
                .ToArray();
            Assert.Equal(2, layoutPlaceholders.Length);
            Assert.Equal(PowerPointPlaceholderType.Title, layoutPlaceholders[0].PlaceholderType);
            Assert.Equal(0U, layoutPlaceholders[0].PlaceholderIndex);
            Assert.Equal(PowerPointPlaceholderType.SubTitle, layoutPlaceholders[1].PlaceholderType);
            Assert.Equal(1U, layoutPlaceholders[1].PlaceholderIndex);
            PowerPointSlideBackground background = slide.GetBackground();
            Assert.Equal(PowerPointSlideBackgroundKind.SolidColor, background.Kind);
            Assert.Equal("FFFFFF", background.Color);
            var master = PowerPointPackageFixture.MasterPart(PowerPointPackageFixture.LayoutPart(slide));
            var masterShapes = new P.SlideMaster(Encoding.UTF8.GetString(master.Root.OuterXml()))
                .CommonSlideData!.ShapeTree!.Elements<P.Shape>().ToArray();
            Assert.Contains(masterShapes, shape => shape.TextBody?.InnerText == "Click to edit the title text format");
            Assert.Equal(3, slide.TextBoxes.Count());
            Assert.Contains(slide.TextBoxes, textBox => textBox.Text == "OfficeIMO PowerPoint Basics");
            PowerPointTextBox projectedTitle = Assert.Single(slide.TextBoxes,
                textBox => textBox.Text == "OfficeIMO PowerPoint Basics");
            Assert.Equal(0U, projectedTitle.ShapePlaceholderIndex);
            Assert.Equal(PowerPointPlaceholderSize.Full, projectedTitle.ShapePlaceholderSize);
            P.Shape titleShape = PowerPointPackageFixture.ReadShapeMarkup(projectedTitle);
            Assert.NotNull(titleShape.ShapeProperties!.GetFirstChild<A.NoFill>());
            Assert.NotNull(titleShape.ShapeProperties.GetFirstChild<A.Outline>()?.GetFirstChild<A.NoFill>());
            slide.AddTextBox("Edited after binary import");

            using var pptx = new System.IO.MemoryStream(presentation.ToBytes());
            using PowerPointDocument reopened = PowerPointDocument.Load(pptx);
            Assert.Contains(reopened.Slides[0].TextBoxes, textBox => textBox.Text == "Edited after binary import");
        }

        [Fact]
        public void OfficeArtStyleProjection_MapsSupportedSolidAndLineProperties() {
            OfficeArtShapeStyle style = OfficeArtShapeStyle.Decode(new[] {
                new OfficeArtProperty(0, 0x0181, 0x00332211U),
                new OfficeArtProperty(1, 0x0182, 0x00008000U),
                new OfficeArtProperty(2, 0x01BF, 0x00100010U),
                new OfficeArtProperty(3, 0x01C0, 0x00665544U),
                new OfficeArtProperty(4, 0x01C1, 0x0000C000U),
                new OfficeArtProperty(5, 0x01CB, 12700U),
                new OfficeArtProperty(6, 0x01CE, 3U),
                new OfficeArtProperty(7, 0x01D0, 1U),
                new OfficeArtProperty(8, 0x01D2, 0U),
                new OfficeArtProperty(9, 0x01D3, 2U),
                new OfficeArtProperty(10, 0x01D6, 1U),
                new OfficeArtProperty(11, 0x01D7, 2U),
                new OfficeArtProperty(12, 0x01FF, 0x00080008U)
            });
            var source = new LegacyPptShape(LegacyPptShapeKind.Rectangle, 1, 1, 0,
                new LegacyPptBounds(0, 0, 100, 100), string.Empty, placeholder: null,
                style, "112233", "445566");
            var properties = new DocumentFormat.OpenXml.Presentation.ShapeProperties(
                new A.Transform2D(),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle });

            var node = PowerPointPackageFixture.ReadNode(properties);
            PowerPointDocument.ApplyLegacyShapeStyle(node, source);
            properties = new P.ShapeProperties(Encoding.UTF8.GetString(node.OuterXml()));

            A.RgbColorModelHex fill = properties.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!;
            Assert.Equal("112233", fill.Val!.Value);
            Assert.Equal(50000, fill.GetFirstChild<A.Alpha>()!.Val!.Value);
            A.Outline outline = properties.GetFirstChild<A.Outline>()!;
            Assert.Equal(12700, outline.Width!.Value);
            Assert.Equal(A.LineCapValues.Flat, outline.CapType!.Value);
            Assert.Equal("445566", outline.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
            Assert.Equal(75000, outline.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!
                .GetFirstChild<A.Alpha>()!.Val!.Value);
            Assert.Equal(A.PresetLineDashValues.SystemDashDot,
                outline.GetFirstChild<A.PresetDash>()!.Val!.Value);
            Assert.NotNull(outline.GetFirstChild<A.Miter>());
            A.HeadEnd head = outline.GetFirstChild<A.HeadEnd>()!;
            Assert.Equal(A.LineEndValues.Triangle, head.Type!.Value);
            Assert.Equal(A.LineEndWidthValues.Small, head.Width!.Value);
            Assert.Equal(A.LineEndLengthValues.Large, head.Length!.Value);
        }

        [Theory]
        [InlineData(".pot", PowerPointFileFormat.Pot)]
        [InlineData(".pps", PowerPointFileFormat.Pps)]
        public void NormalLoad_PreservesLegacyExtensionSemantics(string extension, PowerPointFileFormat format) {
            string copy = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + extension);
            try {
                File.Copy(FixturePath, copy);
                using PowerPointDocument presentation = PowerPointDocument.Load(copy);
                Assert.Equal(format, presentation.SourceFormat);
                Assert.Single(presentation.Slides);
            } finally {
                if (File.Exists(copy)) File.Delete(copy);
            }
        }

        [Fact]
        public void NormalLoad_RejectsOtherLegacyOfficeFamiliesClearly() {
            string doc = Path.Combine(AppContext.BaseDirectory, "Documents", "LegacyDocCorpus", "ComSimpleParagraphs.doc");
            string xls = Path.Combine(AppContext.BaseDirectory, "Documents", "LegacyXlsCorpus",
                "openpreserve-format-corpus", "valid.xls");

            OfficeInvalidFileException wordError = Assert.Throws<OfficeInvalidFileException>(() => PowerPointDocument.Load(doc));
            OfficeInvalidFileException excelError = Assert.Throws<OfficeInvalidFileException>(() => PowerPointDocument.Load(xls));
            Assert.Equal(OfficeLimitOwners.PowerPoint, wordError.Owner);
            Assert.Equal(OfficeLimitOwners.PowerPoint, excelError.Owner);

            Assert.Contains("legacy Word", wordError.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("legacy Excel", excelError.Message, StringComparison.OrdinalIgnoreCase);

            var boundedOptions = new PowerPointLoadOptions {
                LegacyPptImportOptions = new LegacyPptImportOptions {
                    MaxInputBytes = 1
                }
            };
            OfficeLimitExceededException boundedWord = Assert.Throws<
                OfficeLimitExceededException>(() => PowerPointDocument.Load(doc,
                    boundedOptions));
            OfficeLimitExceededException boundedExcel = Assert.Throws<
                OfficeLimitExceededException>(() => PowerPointDocument.Load(xls,
                    boundedOptions));
            Assert.Equal("MaxInputBytes", boundedWord.LimitName);
            Assert.Equal("MaxInputBytes", boundedExcel.LimitName);
            Assert.Contains("exceeds", boundedWord.Message,
                StringComparison.OrdinalIgnoreCase);
            Assert.Contains("exceeds", boundedExcel.Message,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void NormalLoad_PrefersZipContentOverMisleadingPptExtension() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".ppt");
            try {
                using (PowerPointDocument created = PowerPointDocument.Create()) {
                    created.AddSlide().AddTextBox("Actually Open XML");
                    File.WriteAllBytes(path, created.ToBytes());
                }

                using PowerPointDocument loaded = PowerPointDocument.Load(path);
                Assert.Equal(PowerPointFileFormat.Pptx, loaded.SourceFormat);
                Assert.Contains(loaded.Slides[0].TextBoxes, textBox => textBox.Text == "Actually Open XML");
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void NativeWriter_RoundTripsTextAndBasicShapesAcrossTwoSlides() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide first = presentation.AddSlide();
            first.AddTitle("Binary title",global::OfficeIMO.OfficeLength.Emus(540000),global::OfficeIMO.OfficeLength.Emus(360000),global::OfficeIMO.OfficeLength.Emus(7200000),global::OfficeIMO.OfficeLength.Emus(700000));
            first.AddTextBox("Line one\nLine two",global::OfficeIMO.OfficeLength.Emus(540000),global::OfficeIMO.OfficeLength.Emus(1200000),global::OfficeIMO.OfficeLength.Emus(6000000),global::OfficeIMO.OfficeLength.Emus(1800000));
            first.AddRectangle(OfficeIMO.OfficeLength.Emus(600000), OfficeIMO.OfficeLength.Emus(3300000), OfficeIMO.OfficeLength.Emus(1200000), OfficeIMO.OfficeLength.Emus(700000));
            first.AddEllipse(OfficeIMO.OfficeLength.Emus(2100000), OfficeIMO.OfficeLength.Emus(3300000), OfficeIMO.OfficeLength.Emus(1200000), OfficeIMO.OfficeLength.Emus(700000));
            first.AddShape(OfficePresetShapeType.Line, OfficeIMO.OfficeLength.Emus(3600000), OfficeIMO.OfficeLength.Emus(3300000), OfficeIMO.OfficeLength.Emus(1600000), OfficeIMO.OfficeLength.Emus(400000));
            presentation.AddSlide().AddTextBox("Second slide",global::OfficeIMO.OfficeLength.Emus(700000),global::OfficeIMO.OfficeLength.Emus(700000),global::OfficeIMO.OfficeLength.Emus(5000000),global::OfficeIMO.OfficeLength.Emus(1000000));

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite);
            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });

            LegacyPptDocument binary = LegacyPptDocument.Load(bytes);
            Assert.Equal(2, binary.Slides.Count);
            Assert.Contains(binary.Slides[0].Shapes, shape => shape.Text == "Binary title");
            Assert.Contains(binary.Slides[0].Shapes, shape => shape.Kind == LegacyPptShapeKind.Rectangle);
            Assert.Contains(binary.Slides[0].Shapes, shape => shape.Kind == LegacyPptShapeKind.Ellipse);
            Assert.Contains(binary.Slides[0].Shapes, shape => shape.Kind == LegacyPptShapeKind.Line);

            using var stream = new MemoryStream(bytes);
            using PowerPointDocument projected = PowerPointDocument.Load(stream);
            Assert.Equal(PowerPointFileFormat.Ppt, projected.SourceFormat);
            Assert.Equal(2, projected.Slides.Count);
            Assert.Contains(projected.Slides[1].TextBoxes, textBox => textBox.Text == "Second slide");
        }

        [Fact]
        public void NativeWriter_RoundTripsHiddenSlideState() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("Visible");
            PowerPointSlide hidden = presentation.AddSlide();
            hidden.AddTextBox("Hidden");
            hidden.Hidden = true;

            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            Assert.False(legacy.Slides[0].Hidden);
            Assert.True(legacy.Slides[1].Hidden);
            using var stream = new MemoryStream(bytes);
            using PowerPointDocument reopened = PowerPointDocument.Load(stream);
            Assert.False(reopened.Slides[0].Hidden);
            Assert.True(reopened.Slides[1].Hidden);
        }

        [Fact]
        public void ImportedBinaryHiddenState_TogglesThroughIncrementalEdits() {
            byte[] hiddenBytes;
            using (PowerPointDocument presentation = PowerPointDocument.Load(FixturePath)) {
                presentation.Slides[0].Hidden = true;
                Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
                hiddenBytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument hidden = LegacyPptDocument.Load(hiddenBytes);
            Assert.True(hidden.Slides[0].Hidden);

            using var input = new MemoryStream(hiddenBytes);
            using PowerPointDocument reopened = PowerPointDocument.Load(input);
            reopened.Slides[0].Hidden = false;
            Assert.True(reopened.AnalyzeLegacyPptWrite().CanWrite);
            LegacyPptDocument visible = LegacyPptDocument.Load(
                reopened.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            Assert.False(visible.Slides[0].Hidden);
            Assert.Equal(hidden.Package.UserEdits.Count + 1, visible.Package.UserEdits.Count);
        }

        [Fact]
        public void ImportedBinarySlideOrder_RequiresExplicitFreshRewrite() {
            byte[] sourceBytes;
            using (PowerPointDocument created = PowerPointDocument.Create()) {
                created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("First");
                created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Second");
                created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Third");
                sourceBytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument source = LegacyPptDocument.Load(sourceBytes);
            using var input = new MemoryStream(sourceBytes);
            using PowerPointDocument presentation = PowerPointDocument.Load(input);
            presentation.MoveSlide(0, 2);

            PptWritePreflightReport report = presentation
                .AnalyzeLegacyPptWrite();
            Assert.False(report.CanWrite);
            Assert.Contains(report.Findings, finding =>
                finding.Code == "ppt-write-import-loss");
            Assert.Throws<OfficeConversionException>(() =>
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeLossPolicy.Report
                    }));
            Assert.Equal(new[] { "Second", "Third", "First" }, saved.Slides.Select(slide =>
                slide.Shapes.Single(shape => shape.Kind == LegacyPptShapeKind.TextBox).Text));
            Assert.False(saved.Package.DocumentStream.AsSpan(0,
                    Math.Min(saved.Package.DocumentStream.Length,
                        source.Package.DocumentStream.Length))
                .SequenceEqual(source.Package.DocumentStream.AsSpan(0,
                    Math.Min(saved.Package.DocumentStream.Length,
                        source.Package.DocumentStream.Length))));
        }

        [Fact]
        public void ImportedBinarySlideDeletion_RequiresExplicitFreshRewrite() {
            byte[] sourceBytes;
            using (PowerPointDocument created = PowerPointDocument.Create()) {
                created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Keep first");
                created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Delete middle");
                created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Keep last");
                sourceBytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            using var input = new MemoryStream(sourceBytes);
            using PowerPointDocument presentation = PowerPointDocument.Load(input);
            presentation.RemoveSlide(1);

            PptWritePreflightReport report = presentation
                .AnalyzeLegacyPptWrite();
            Assert.False(report.CanWrite);
            Assert.Contains(report.Findings, finding =>
                finding.Code == "ppt-write-import-loss");
            Assert.Throws<OfficeConversionException>(() =>
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeLossPolicy.Report
                    }));
            Assert.Equal(new[] { "Keep first", "Keep last" }, saved.Slides.Select(slide =>
                slide.Shapes.Single(shape => shape.Kind == LegacyPptShapeKind.TextBox).Text));
            Assert.DoesNotContain(saved.Slides, slide => slide.Shapes.Any(shape =>
                shape.Text == "Delete middle"));
        }

        [Fact]
        public void ImportedBinarySlideAddition_RequiresExplicitFreshRewrite() {
            LegacyPptDocument source = LegacyPptDocument.Load(FixturePath);
            using PowerPointDocument presentation = PowerPointDocument.Load(FixturePath);
            PowerPointSlide added = presentation.AddSlide();
            added.AddTextBox("Incremental new slide",global::OfficeIMO.OfficeLength.Emus(200000),global::OfficeIMO.OfficeLength.Emus(200000),global::OfficeIMO.OfficeLength.Emus(4000000),global::OfficeIMO.OfficeLength.Emus(700000));
            added.AddRectangle(OfficeIMO.OfficeLength.Emus(300000), OfficeIMO.OfficeLength.Emus(1200000), OfficeIMO.OfficeLength.Emus(1200000), OfficeIMO.OfficeLength.Emus(600000));
            added.Hidden = true;

            PptWritePreflightReport report = presentation
                .AnalyzeLegacyPptWrite();
            Assert.False(report.CanWrite);
            Assert.Contains(report.Findings, finding =>
                finding.Code == "ppt-write-import-loss");
            Assert.Throws<OfficeConversionException>(() =>
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeLossPolicy.Report
                    }));

            Assert.Equal(2, saved.Slides.Count);
            Assert.Contains(saved.Slides[0].Shapes, shape => shape.Text == "OfficeIMO PowerPoint Basics");
            Assert.Contains(saved.Slides[1].Shapes, shape => shape.Text == "Incremental new slide");
            Assert.Contains(saved.Slides[1].Shapes, shape => shape.Kind == LegacyPptShapeKind.Rectangle);
            Assert.True(saved.Slides[1].Hidden);
            Assert.Equal(source.Slides[0].MasterId, saved.Slides[1].MasterId);
            Assert.Equal(LegacyPptSlideLayoutType.TitleSlide, saved.Slides[1].Layout);
            Assert.Equal(LegacyPptPlaceholderKind.Title,
                saved.Slides[1].LayoutPlaceholderTypes[0]);
            Assert.Equal(LegacyPptPlaceholderKind.Subtitle,
                saved.Slides[1].LayoutPlaceholderTypes[1]);
            Assert.False(saved.Package.DocumentStream.AsSpan(0,
                    Math.Min(saved.Package.DocumentStream.Length,
                        source.Package.DocumentStream.Length))
                .SequenceEqual(source.Package.DocumentStream.AsSpan(0,
                    Math.Min(saved.Package.DocumentStream.Length,
                        source.Package.DocumentStream.Length))));
        }

        [Fact]
        public void ImportedBinarySlideAddition_PreservesSelectedBinaryMaster() {
            LegacyPptDocument source = LegacyPptDocument.Load(FixturePath);
            LegacyPptMaster selectedMaster = source.Masters.Where(master => master.IsMainMaster).ElementAt(1);
            using PowerPointDocument presentation = PowerPointDocument.Load(FixturePath);
            PowerPointSlide added = presentation.AddSlide(masterIndex: 1, layoutIndex: 0);
            added.AddTextBox("Uses second binary master",global::OfficeIMO.OfficeLength.Emus(200000),global::OfficeIMO.OfficeLength.Emus(200000),global::OfficeIMO.OfficeLength.Emus(4000000),global::OfficeIMO.OfficeLength.Emus(700000));

            PowerPointPackageFixture.InspectSlide(added, savedPart =>
                Assert.Equal($"Binary Main Master {selectedMaster.MasterId:X8}",
                    savedPart.SlideLayoutPart!.SlideLayout!.CommonSlideData!.Name!.Value));
            Assert.True(presentation.LegacyPptProjectionMap!.TryGetMasterId(added,
                out uint projectedMasterId));
            Assert.Equal(selectedMaster.MasterId, projectedMasterId);

            PptWritePreflightReport report = presentation
                .AnalyzeLegacyPptWrite();
            Assert.False(report.CanWrite);
            Assert.Contains(report.Findings, finding =>
                finding.Code == "ppt-write-import-loss");
            Assert.Throws<OfficeConversionException>(() =>
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeLossPolicy.Report
                    }));

            Assert.Equal(selectedMaster.MasterId, saved.Slides[1].MasterId);
            Assert.Contains(saved.Slides[1].Shapes, shape => shape.Text == "Uses second binary master");
        }

        [Fact]
        public void NativeWriter_BlocksKnownLossUnlessExplicitlyAllowed() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddChart();

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.True(preflight.HasConversionLoss);
            Assert.Throws<OfficeConversionException>(() => presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));

            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,  LossPolicy = OfficeLossPolicy.Report });
            Assert.NotEmpty(bytes);
            Assert.Single(LegacyPptDocument.Load(bytes).Slides);
        }

        [Fact]
        public void NativeWriter_PreflightReportsUnsupportedTransitionAndVisualStyleLoss() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.Transition = PowerPointSlideTransition.Morph;
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            shape.Fill(OfficeColor.Parse("FF0000"));
            shape.Glow(OfficeColor.Parse("4472C4"), radius: OfficeIMO.OfficeLength.Points(4D));

            PptWritePreflightReport report = presentation.AnalyzeLegacyPptWrite();

            Assert.Contains(report.Findings, finding => finding.Code == "ppt-write-transition");
            Assert.Contains(report.Findings, finding => finding.Code == "ppt-write-shape-style");
        }

        [Fact]
        public void AssociatedLegacyStream_SavePreservesBinaryFormat() {
            byte[] source = File.ReadAllBytes(FixturePath);
            using var stream = new MemoryStream();
            stream.Write(source, 0, source.Length);
            stream.Position = 0;

            using (PowerPointDocument presentation = PowerPointDocument.Load(stream)) {
                presentation.Slides[0].AddTextBox("Saved back as binary");
                Assert.Throws<OfficeConversionException>(() => presentation.Save());
                var options = new PowerPointSaveOptions { LossPolicy = OfficeLossPolicy.Report };
                presentation.Save(options);
                Assert.Null(options.ExplicitFormat);

                LegacyPptDocument legacy = LegacyPptDocument.Load(stream.ToArray());
                Assert.Contains(legacy.Slides[0].Shapes, shape => shape.Text == "Saved back as binary");

                presentation.Save(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptx });
            }

            Assert.Equal((byte)'P', stream.ToArray()[0]);
            Assert.Equal((byte)'K', stream.ToArray()[1]);
        }

        [Theory]
        [InlineData(".ppt")]
        [InlineData(".pot")]
        [InlineData(".pps")]
        public void SaveCopy_UsesBinaryWriterForLegacyExtensions(string extension) {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + extension);
            try {
                using PowerPointDocument presentation = PowerPointDocument.Create();
                presentation.AddSlide().AddTextBox("Legacy extension");
                presentation.SaveCopy(path);

                LegacyPptDocument binary = LegacyPptDocument.Load(path);
                Assert.Single(binary.Slides);
                Assert.Contains(binary.Slides[0].Shapes, shape => shape.Text == "Legacy extension");
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public async Task NativeWriter_AsyncPathAndStreamOverloadsProduceBinaryFiles() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".ppt");
            try {
                await using PowerPointDocument presentation = PowerPointDocument.Create(path);
                presentation.AddSlide().AddTextBox("Async binary");

                await presentation.SaveAsync();
                Assert.Contains(LegacyPptDocument.Load(path).Slides[0].Shapes,
                    shape => shape.Text == "Async binary");

                using var stream = new MemoryStream();
                await presentation.SaveAsync(stream, new PowerPointSaveOptions { Format = PowerPointFileFormat.Pps });
                Assert.Contains(LegacyPptDocument.Load(stream.ToArray()).Slides[0].Shapes,
                    shape => shape.Text == "Async binary");
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }
    }
}
