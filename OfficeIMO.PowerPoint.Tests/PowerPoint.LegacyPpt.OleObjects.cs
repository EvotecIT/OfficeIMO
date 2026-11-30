using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Capabilities;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.Tests.Pdf;
using OpenMcdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using CfbVersion = OpenMcdf.Version;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        [Fact]
        public void AddingOleStorageRejectsAnInvalidContentTypeBeforeEditingThePackage() {
            using var deck = PowerPointDocument.Create();
            PowerPointSlide slide = deck.AddSlide();
            using var storage = new MemoryStream(CreateOleTestStorage("OLE content type"));

            Assert.Throws<ArgumentException>(() => slide.AddOleObject(storage, "Package", contentType: "not-a-mime-type"));

            Assert.Empty(slide.OleObjects);
            Assert.DoesNotContain(PowerPointUnchangedSaveTests.ReadParts(deck.ToBytes()).Keys,
                name => name.Contains("/embeddings/embeddedObject", StringComparison.Ordinal));
            Assert.False(deck.IsSdkLoaded);
        }

        [Fact]
        public void LinkedOleObjectRetainsAnAuthoredAbsoluteFileUriAndItsStoredTarget() {
            using var deck = PowerPointDocument.Create();
            var target = new Uri(Path.Combine(Path.GetTempPath(), "Source.xlsx"), UriKind.Absolute);
            PowerPointOleObject ole = deck.AddSlide().AddLinkedOleObject(target, "Excel.Sheet.12");

            Assert.Equal(target, ole.LinkUri);
            Assert.False(deck.IsSdkLoaded);

            byte[] output = deck.ToBytes();
            var relationships = PowerPointUnchangedSaveTests.ReadXml(output, "ppt/slides/_rels/slide1.xml.rels");
            Assert.Contains(relationships.Root!.Elements(), element =>
                (string?)element.Attribute("Target") == target.OriginalString && (string?)element.Attribute("TargetMode") == "External");
            using var reopened = PowerPointDocument.Load(new MemoryStream(output));
            Assert.Equal(new Uri(target.OriginalString, UriKind.RelativeOrAbsolute), Assert.Single(reopened.Slides[0].OleObjects).LinkUri);
        }

        [Fact]
        public void FreshEmbeddedOleObject_WritesNativeStorageAndProjectsToEditableModel() {
            byte[] storageBytes = CreateOleTestStorage("Fresh OLE payload");
            byte[] binary;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = created.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                using var storage = new MemoryStream(storageBytes,
                    writable: false);
                PowerPointOleObject ole = slide.AddOleObject(storage,
                    "Package", OfficeIMO.OfficeLength.Emus(12700L), OfficeIMO.OfficeLength.Emus(25400L), OfficeIMO.OfficeLength.Emus(2743200L), OfficeIMO.OfficeLength.Emus(1828800L));
                ole.ShowAsIcon = true;
                ole.FollowColorScheme =
                    PowerPointOleFollowColorScheme.TextAndBackground;

                Assert.Equal(PowerPointShapeContentType.OleObject,
                    ole.ShapeContentType);
                Assert.Equal("Package", ole.ProgId);
                Assert.Equal(storageBytes, ole.GetData());
                Assert.False(created.IsSdkLoaded);
                Assert.Empty(created.ValidateDocument());

                LegacyPptWritePreflightReport preflight = created
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                binary = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument neutral = LegacyPptDocument.Load(binary);
            LegacyPptEmbeddedOleObject embedded = Assert.Single(
                neutral.OleObjects);
            Assert.False(embedded.WasCompressed);
            Assert.Equal(LegacyPptOleDrawAspect.Icon,
                embedded.DrawAspect);
            Assert.Equal(LegacyPptOleColorFollow.TextAndBackground,
                embedded.ColorFollow);
            Assert.Equal("Package", embedded.ProgId);
            Assert.Equal(storageBytes, embedded.GetBytes());
            Assert.Equal(1, neutral.CreateImportReport()
                .EmbeddedOleObjectCount);
            Assert.Equal(storageBytes.Length, neutral.CreateImportReport()
                .EmbeddedOleObjectByteCount);
            Assert.Equal(0, neutral.CreateImportReport()
                .CompressedEmbeddedOleObjectCount);
            Assert.Equal(0x1011, neutral.Package.PersistObjects[
                embedded.PersistId].RecordType);
            LegacyPptShape shape = Assert.Single(neutral.Slides[0].Shapes);
            Assert.Equal(LegacyPptShapeKind.OleObject, shape.Kind);
            Assert.Same(embedded, shape.OleObject);
            Assert.DoesNotContain(neutral.Diagnostics, diagnostic =>
                diagnostic.Code.StartsWith("ppt-ole-",
                    StringComparison.Ordinal));

            using var input = new MemoryStream(binary);
            using PowerPointDocument projected =
                PowerPointDocument.Load(input);
            PowerPointOleObject projectedOle = Assert.IsType<
                PowerPointOleObject>(Assert.Single(projected.Slides[0].Shapes));
            Assert.Equal("Package", projectedOle.ProgId);
            Assert.True(projectedOle.ShowAsIcon);
            Assert.Equal(PowerPointOleFollowColorScheme.TextAndBackground,
                projectedOle.FollowColorScheme);
            Assert.Equal(storageBytes, projectedOle.GetData());
            Assert.Empty(projected.ValidateDocument());
            LegacyPptWritePreflightReport projectedPreflight = projected
                .AnalyzeLegacyPptWrite();
            Assert.False(projectedPreflight.CanWrite);
            Assert.Contains(projectedPreflight.Findings, finding =>
                finding.Code == "ppt-write-preserved-ole");
            Assert.Throws<NotSupportedException>(() =>
                projected.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            Assert.Equal(binary, projected.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                    LossPolicy = OfficeConversionLossPolicy.Allow
                }));
        }

        [Fact]
        public void EmbeddedOleObject_WithMissingRelationshipIsReportedByPreflight() {
            using PowerPointDocument created = PowerPointDocument.Create();
            PowerPointSlide slide = created.AddSlide(PowerPointSlideLayoutType.Blank);
            using var storage = new MemoryStream(CreateOleTestStorage("Missing part"), writable: false);
            PowerPointOleObject ole = slide.AddOleObject(storage, "Package");
            ((P.GraphicFrame)ole.Element).Graphic!.GraphicData!.GetFirstChild<P.OleObject>()!.Id = "rIdMissing";

            LegacyPptWritePreflightReport preflight = created.AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding => finding.Description.Contains("rIdMissing", StringComparison.Ordinal));
        }

        [Fact]
        public void FreshEmbeddedOleObject_WritesExplicitPreviewImageAndEffects() {
            byte[] storageBytes = CreateOleTestStorage("OLE preview");
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(23, 91, 177);
            byte[] binary;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = created.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                using var storage = new MemoryStream(storageBytes,
                    writable: false);
                PowerPointOleObject ole = slide.AddOleObject(storage,
                    "Package", OfficeIMO.OfficeLength.Emus(12700L), OfficeIMO.OfficeLength.Emus(25400L), OfficeIMO.OfficeLength.Emus(2743200L), OfficeIMO.OfficeLength.Emus(1828800L));
                ImagePart imagePart = slide.SlidePart.AddImagePart(
                    DocumentFormat.OpenXml.Packaging.ImagePartType.Png);
                using (var image = new MemoryStream(imageBytes,
                           writable: false)) {
                    imagePart.FeedData(image);
                }
                P.Picture preview = Assert.IsType<P.GraphicFrame>(ole.Element)
                    .Graphic!.GraphicData!.GetFirstChild<P.OleObject>()!
                    .GetFirstChild<P.Picture>()!;
                preview.BlipFill = new P.BlipFill(
                    new A.Blip(
                        new A.Grayscale(),
                        new A.ColorReplacement(
                            new A.RgbColorModelHex { Val = "ED7D31" })) {
                        Embed = slide.SlidePart.GetIdOfPart(imagePart)
                    },
                    new A.SourceRectangle { Left = 10000, Top = 20000 },
                    new A.Stretch(new A.FillRectangle()));

                Assert.Empty(created.ValidateDocument());
                LegacyPptWritePreflightReport preflight = created
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                binary = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument neutral = LegacyPptDocument.Load(binary);
            LegacyPptShape shape = Assert.Single(neutral.Slides[0].Shapes);
            Assert.Equal(LegacyPptShapeKind.OleObject, shape.Kind);
            Assert.Equal(imageBytes, Assert.IsType<OfficeArtBlipStoreEntry>(
                shape.Picture).ImageBytes);
            Assert.Equal(6554, shape.PictureProperties.CropFromLeftRaw);
            Assert.Equal(13107, shape.PictureProperties.CropFromTopRaw);
            Assert.True(shape.PictureProperties.Grayscale);
            Assert.Equal("ED7D31", shape.PictureRecolorColor);
            Assert.Equal(1U, Assert.Single(neutral.BlipStoreEntries)
                .ReferenceCount);

            using var input = new MemoryStream(binary, writable: false);
            using PowerPointDocument projected =
                PowerPointDocument.Load(input);
            PowerPointOleObject projectedOle = Assert.IsType<
                PowerPointOleObject>(Assert.Single(projected.Slides[0].Shapes));
            Assert.Equal(storageBytes, projectedOle.GetData());
            P.Picture projectedPreview = Assert.IsType<P.GraphicFrame>(
                    projectedOle.Element).Graphic!.GraphicData!
                .GetFirstChild<P.OleObject>()!.GetFirstChild<P.Picture>()!;
            A.Blip projectedBlip = Assert.IsType<A.Blip>(
                projectedPreview.BlipFill!.Blip);
            Assert.NotNull(projectedBlip.GetFirstChild<A.Grayscale>());
            Assert.Equal("ED7D31", projectedBlip
                .GetFirstChild<A.ColorReplacement>()!
                .GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);
            Assert.InRange(projectedPreview.BlipFill.SourceRectangle!
                .Left!.Value, 9999, 10001);
            Assert.InRange(projectedPreview.BlipFill.SourceRectangle!
                .Top!.Value, 19999, 20001);
            ImagePart projectedImage = Assert.IsType<ImagePart>(
                projected.Slides[0].SlidePart.GetPartById(
                    projectedBlip.Embed!.Value!));
            using var projectedBytes = new MemoryStream();
            using (Stream projectedImageStream = projectedImage.GetStream(
                       FileMode.Open, FileAccess.Read)) {
                projectedImageStream.CopyTo(projectedBytes);
            }
            Assert.Equal(imageBytes, projectedBytes.ToArray());
            Assert.Empty(projected.ValidateDocument());
            LegacyPptWritePreflightReport projectedPreflight = projected
                .AnalyzeLegacyPptWrite();
            Assert.False(projectedPreflight.CanWrite);
            Assert.Contains(projectedPreflight.Findings, finding =>
                finding.Code == "ppt-write-preserved-ole");
            Assert.Throws<NotSupportedException>(() =>
                projected.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            Assert.Equal(binary, projected.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                    LossPolicy = OfficeConversionLossPolicy.Allow
                }));
        }

        [Fact]
        public void RemovingOleObjectRemovesUnreferencedPreviewImage() {
            byte[] storageBytes = CreateOleTestStorage("Removed OLE preview");
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(12, 34, 56);
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);
            using var storage = new MemoryStream(storageBytes,
                writable: false);
            PowerPointOleObject ole = slide.AddOleObject(storage, "Package");
            ImagePart imagePart = slide.SlidePart.AddImagePart(
                DocumentFormat.OpenXml.Packaging.ImagePartType.Png);
            using (var image = new MemoryStream(imageBytes,
                       writable: false)) {
                imagePart.FeedData(image);
            }
            P.Picture preview = Assert.IsType<P.GraphicFrame>(ole.Element)
                .Graphic!.GraphicData!.GetFirstChild<P.OleObject>()!
                .GetFirstChild<P.Picture>()!;
            preview.BlipFill = new P.BlipFill(new A.Blip {
                Embed = slide.SlidePart.GetIdOfPart(imagePart)
            }, new A.Stretch(new A.FillRectangle()));

            ole.Remove();

            Assert.Empty(slide.SlidePart.ImageParts);
            Assert.Empty(slide.SlidePart.EmbeddedObjectParts);
            Assert.Empty(slide.Shapes);
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void RemovingGroupCleansDescendantOlePreviewAnimationAndSound() {
            byte[] storageBytes = CreateOleTestStorage("Grouped removal");
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(91, 82, 73);
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);
            using var storage = new MemoryStream(storageBytes,
                writable: false);
            PowerPointOleObject ole = slide.AddOleObject(storage,
                "Package");
            PowerPointAutoShape marker = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(1200000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(600000), OfficeIMO.OfficeLength.Emus(600000));
            using (var sound = new MemoryStream(CreateMediaWavePayload(), writable: false)) {
                marker.SetClickSound(sound, "Grouped action sound");
            }
            ImagePart imagePart = slide.SlidePart.AddImagePart(
                DocumentFormat.OpenXml.Packaging.ImagePartType.Png);
            using (var image = new MemoryStream(imageBytes,
                       writable: false)) {
                imagePart.FeedData(image);
            }
            P.Picture preview = Assert.IsType<P.GraphicFrame>(ole.Element)
                .Graphic!.GraphicData!.GetFirstChild<P.OleObject>()!
                .GetFirstChild<P.Picture>()!;
            preview.BlipFill = new P.BlipFill(new A.Blip {
                Embed = slide.SlidePart.GetIdOfPart(imagePart)
            }, new A.Stretch(new A.FillRectangle()));
            PowerPointGroupShape group = slide.GroupShapes(
                new PowerPointShape[] { ole, marker }, "Removed group");
            slide.AddClassicAnimation(marker,
                PowerPointClassicAnimationEffect.Fade);
            group.Remove();

            Assert.Empty(slide.Shapes);
            Assert.Empty(slide.ClassicAnimations);
            using var package = PowerPointPackageFixture.Open(presentation);
            var slidePart = package.PresentationPart!.SlideParts.Single();
            Assert.Empty(slidePart.EmbeddedObjectParts);
            Assert.Empty(slidePart.ImageParts);
            Assert.Empty(slidePart.DataPartReferenceRelationships);
            Assert.Empty(package.DataParts);
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void EmbeddedOleObjectAndVbaProject_UseDistinctNativePersistObjects() {
            byte[] oleStorage = CreateOleTestStorage("OLE and VBA");
            byte[] vbaProject = CreateVbaTestProject("OleVbaModule",
                "Sub OleVba()\nEnd Sub");
            byte[] binary;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = created.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                using var storage = new MemoryStream(oleStorage,
                    writable: false);
                slide.AddOleObject(storage, "Package");
                SetVbaProject(created, vbaProject);
                Assert.Empty(created.ValidateDocument());
                binary = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument neutral = LegacyPptDocument.Load(binary);
            LegacyPptEmbeddedOleObject ole = Assert.Single(neutral.OleObjects);
            LegacyPptVbaProject vba = Assert.IsType<LegacyPptVbaProject>(
                neutral.VbaProject);
            Assert.NotEqual(ole.PersistId, vba.PersistId);
            Assert.Equal(oleStorage, ole.GetBytes());
            Assert.Equal(vbaProject, vba.GetBytes());

            using var input = new MemoryStream(binary);
            using PowerPointDocument projected =
                PowerPointDocument.Load(input);
            Assert.Equal(oleStorage, Assert.IsType<PowerPointOleObject>(
                Assert.Single(projected.Slides[0].Shapes)).GetData());
            Assert.Equal(vbaProject, ReadVbaProject(projected));
            Assert.Empty(projected.ValidateDocument());
        }

        [Fact]
        public void ImportedEmbeddedOleObject_StorageMetadataAndGeometryUseIncrementalRecords() {
            byte[] originalStorage = CreateOleTestStorage("Original OLE");
            byte[] replacementStorage = CreateOleTestStorage(
                "Replacement OLE");
            byte[] sourceBytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = created.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                using var storage = new MemoryStream(originalStorage,
                    writable: false);
                PowerPointOleObject ole = slide.AddOleObject(storage,
                    "Package", OfficeIMO.OfficeLength.Emus(12700L), OfficeIMO.OfficeLength.Emus(25400L), OfficeIMO.OfficeLength.Emus(2743200L), OfficeIMO.OfficeLength.Emus(1828800L));
                sourceBytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument source = LegacyPptDocument.Load(
                sourceBytes);

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes))
            using (PowerPointDocument imported =
                   PowerPointDocument.Load(input)) {
                PowerPointOleObject ole = Assert.IsType<PowerPointOleObject>(
                    Assert.Single(imported.Slides[0].Shapes));
                using var replacement = new MemoryStream(replacementStorage,
                    writable: false);
                ole.UpdateData(replacement);
                ole.ProgId = "Word.Document.8";
                ole.ShowAsIcon = true;
                ole.FollowColorScheme =
                    PowerPointOleFollowColorScheme.Full;
                ole.Left+= OfficeIMO.OfficeLength.Emus(15875L);

                LegacyPptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.Contains(preflight.Findings, finding =>
                    finding.Code == "ppt-write-preserved-ole");
                Assert.False(preflight.CanWrite);
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(
                savedBytes);
            LegacyPptEmbeddedOleObject embedded = Assert.Single(
                saved.OleObjects);
            Assert.Equal(replacementStorage, embedded.GetBytes());
            Assert.Equal("Word.Document.8", embedded.ProgId);
            Assert.Equal(2U, embedded.SubType);
            Assert.Equal(LegacyPptOleDrawAspect.Icon,
                embedded.DrawAspect);
            Assert.Equal(LegacyPptOleColorFollow.Scheme,
                embedded.ColorFollow);
            Assert.Equal(source.Slides[0].Shapes[0].Bounds.Left + 10,
                saved.Slides[0].Shapes[0].Bounds.Left);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    source.Package.DocumentStream.Length)
                .SequenceEqual(source.Package.DocumentStream));

            using var savedInput = new MemoryStream(savedBytes);
            using PowerPointDocument projected =
                PowerPointDocument.Load(savedInput);
            PowerPointOleObject projectedOle = Assert.IsType<
                PowerPointOleObject>(Assert.Single(projected.Slides[0].Shapes));
            Assert.Equal(replacementStorage, projectedOle.GetData());
            Assert.Equal("Word.Document.8", projectedOle.ProgId);
            Assert.True(projectedOle.ShowAsIcon);
            Assert.Equal(PowerPointOleFollowColorScheme.Full,
                projectedOle.FollowColorScheme);
            Assert.Empty(projected.ValidateDocument());
        }

        [Fact]
        public void EmbeddedOleObject_RejectsInvalidReplacementWithoutChangingPart() {
            byte[] storageBytes = CreateOleTestStorage("Valid OLE");
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);
            using var storage = new MemoryStream(storageBytes,
                writable: false);
            PowerPointOleObject ole = slide.AddOleObject(storage, "Package");

            Assert.Throws<InvalidDataException>(() => ole.UpdateData(
                new MemoryStream(new byte[] { 1, 2, 3, 4 })));
            Assert.Equal(storageBytes, ole.GetData());
        }

        [Fact]
        public void EmbeddedOleObject_BoundsLogicalCompoundExpansion() {
            byte[] valid = CreateOleTestStorage("Bounded OLE");
            byte[] oversizedLogical = (byte[])valid.Clone();
            const ulong StreamSize = 40UL * 1024UL * 1024UL;
            foreach (string name in new[] {
                         "\u0001Ole10Native", "CONTENTS"
                     }) {
                int entry = FindCompoundDirectoryEntry(oversizedLogical,
                    name);
                WriteCompoundUInt64(oversizedLogical, entry + 120,
                    StreamSize);
            }
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);

            InvalidDataException addException = Assert.Throws<
                InvalidDataException>(() => slide.AddOleObject(
                new MemoryStream(oversizedLogical, writable: false),
                "Package"));

            Assert.Contains("exceeds physical bounds",
                addException.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Empty(slide.OleObjects);
            using var original = new MemoryStream(valid, writable: false);
            PowerPointOleObject ole = slide.AddOleObject(original,
                "Package");
            InvalidDataException updateException = Assert.Throws<
                InvalidDataException>(() => ole.UpdateData(
                new MemoryStream(oversizedLogical, writable: false)));
            Assert.Contains("exceeds physical bounds",
                updateException.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(valid, ole.GetData());
        }

        [Fact]
        public void BinaryImport_BoundsOleCompoundValidation() {
            byte[] storageBytes = CreateOleTestStorage(
                "Bounded binary import OLE");
            byte[] binary;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                using var storage = new MemoryStream(storageBytes,
                    writable: false);
                slide.AddOleObject(storage, "Package");
                binary = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(
                binary);
            LegacyPptEmbeddedOleObject ole = Assert.Single(
                original.OleObjects);
            LegacyPptPersistObject persist = original.Package
                .PersistObjects[ole.PersistId];
            Assert.True(persist.RecordBytes.AsSpan(8)
                .SequenceEqual(storageBytes));

            byte[] expandedStorage = (byte[])storageBytes.Clone();
            foreach (string streamName in new[] {
                         "\u0001Ole10Native", "CONTENTS"
                     }) {
                int entry = FindCompoundDirectoryEntry(expandedStorage,
                    streamName);
                WriteCompoundUInt64(expandedStorage, entry + 120,
                    checked((ulong)expandedStorage.Length));
            }
            byte[] document = (byte[])original.Package.DocumentStream
                .Clone();
            Buffer.BlockCopy(expandedStorage, 0, document,
                checked((int)persist.StreamOffset + 8),
                expandedStorage.Length);
            byte[] malicious = original.Package.RewriteCompoundStreams(
                new Dictionary<string, byte[]> {
                    ["PowerPoint Document"] = document
                });

            OfficeInspectionResourceLimitException error = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
                LegacyPptDocument.Load(malicious));
            Assert.Equal("powerpoint", error.Owner);
            Assert.Equal("MaxTotalStreamBytes", error.LimitName);
            Assert.Equal((long)expandedStorage.Length, error.Maximum);
        }

        [Fact]
        public void EmbeddedOleObject_DuplicateOwnsIndependentStorageAndRemovalCleansPart() {
            byte[] originalStorage = CreateOleTestStorage("Original part");
            byte[] duplicateStorage = CreateOleTestStorage("Duplicate part");
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);
            using var source = new MemoryStream(originalStorage,
                writable: false);
            PowerPointOleObject original = slide.AddOleObject(source,
                "Package");

            PowerPointOleObject duplicate = Assert.IsType<PowerPointOleObject>(
                original.Duplicate(OfficeIMO.OfficeLength.Emus(12700L), OfficeIMO.OfficeLength.Emus(12700L)));
            Assert.Equal(2, slide.OleObjects.Count());
            Assert.Equal(originalStorage, duplicate.GetData());
            using (var replacement = new MemoryStream(duplicateStorage,
                       writable: false)) {
                duplicate.UpdateData(replacement);
            }
            Assert.Equal(originalStorage, original.GetData());
            Assert.Equal(duplicateStorage, duplicate.GetData());
            using (var saved = PresentationDocument.Open(new MemoryStream(presentation.ToBytes(), writable: false), false))
                Assert.Equal(2, saved.PresentationPart!.SlideParts.Single().EmbeddedObjectParts.Count());

            original.Remove();

            Assert.Same(duplicate, Assert.Single(slide.OleObjects));
            Assert.False(presentation.IsSdkLoaded);
            using (var saved = PresentationDocument.Open(new MemoryStream(presentation.ToBytes(), writable: false), false))
                Assert.Single(saved.PresentationPart!.SlideParts.Single().EmbeddedObjectParts);
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void EmbeddedOleObject_UpdateDetachesSharedPart() {
            byte[] originalStorage = CreateOleTestStorage("Shared OLE");
            byte[] replacementStorage = CreateOleTestStorage("Detached OLE");
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);
            using var source = new MemoryStream(originalStorage,
                writable: false);
            PowerPointOleObject first = slide.AddOleObject(source,
                "Package");
            first.Duplicate(OfficeLength.Emus(12700L), OfficeLength.Emus(12700L));
            using var fixture = new MemoryStream();
            fixture.Write(presentation.ToBytes());
            fixture.Position = 0;
            using (PresentationDocument input = PresentationDocument.Open(fixture, true)) {
                SlidePart part = Assert.Single(input.PresentationPart!.SlideParts);
                P.OleObject[] objects = part.Slide!.Descendants<P.OleObject>().ToArray();
                string removed = objects[1].Id!.Value!;
                objects[1].Id = objects[0].Id!.Value!;
                part.DeletePart(removed);
                Assert.Single(part.EmbeddedObjectParts);
            }

            fixture.Position = 0;
            using var loaded = PowerPointDocument.Load(fixture);
            PowerPointOleObject[] frames = loaded.Slides[0].OleObjects.ToArray();
            using var replacement = new MemoryStream(replacementStorage, writable: false);
            frames[1].UpdateData(replacement);

            Assert.Equal(originalStorage, frames[0].GetData());
            Assert.Equal(replacementStorage, frames[1].GetData());
            byte[] saved = loaded.ToBytes();
            Assert.False(loaded.IsSdkLoaded);
            using var checkedPackage = PresentationDocument.Open(new MemoryStream(saved, writable: false), false);
            SlidePart checkedSlide = Assert.Single(checkedPackage.PresentationPart!.SlideParts);
            Assert.Equal(2, checkedSlide.EmbeddedObjectParts.Count());
            Assert.Equal(2, checkedSlide.Slide!.Descendants<P.OleObject>().Select(frame => frame.Id!.Value).Distinct().Count());
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(checkedPackage));
        }

        [Fact]
        public void EmbeddedOleObject_UpdateDetachesCrossSlidePartAndOldRelationship() {
            byte[] originalStorage = CreateOleTestStorage(
                "Cross-slide shared OLE");
            byte[] replacementStorage = CreateOleTestStorage(
                "Cross-slide detached OLE");
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide firstSlide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);
            PowerPointSlide secondSlide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);
            using var firstSource = new MemoryStream(originalStorage,
                writable: false);
            using var secondSource = new MemoryStream(originalStorage,
                writable: false);
            firstSlide.AddOleObject(firstSource, "Package");
            secondSlide.AddOleObject(secondSource, "Package");
            const string SharedRelationshipId = "rIdSharedOle";

            using var fixture = new MemoryStream();
            fixture.Write(presentation.ToBytes());
            fixture.Position = 0;
            using (PresentationDocument input = PresentationDocument.Open(fixture, true)) {
                SlidePart[] parts = input.PresentationPart!.SlideParts.ToArray();
                EmbeddedObjectPart shared = Assert.Single(parts[0].EmbeddedObjectParts);
                P.OleObject target = Assert.Single(parts[1].Slide!.Descendants<P.OleObject>());
                parts[1].DeletePart(target.Id!.Value!);
                parts[1].AddPart(shared, SharedRelationshipId);
                target.Id = SharedRelationshipId;
                Assert.Equal(2, shared.GetParentParts().Count());
            }

            fixture.Position = 0;
            using PowerPointDocument reloaded = PowerPointDocument.Load(fixture);
            PowerPointOleObject reloadedFirst = Assert.Single(reloaded.Slides[0].OleObjects);
            PowerPointOleObject reloadedSecond = Assert.Single(reloaded.Slides[1].OleObjects);
            using var replacement = new MemoryStream(replacementStorage, writable: false);
            reloadedSecond.UpdateData(replacement);

            Assert.Equal(originalStorage, reloadedFirst.GetData());
            Assert.Equal(replacementStorage, reloadedSecond.GetData());
            byte[] saved = reloaded.ToBytes();
            Assert.False(reloaded.IsSdkLoaded);
            using PresentationDocument result = PresentationDocument.Open(new MemoryStream(saved, writable: false), false);
            SlidePart[] slides = result.PresentationPart!.SlideParts.ToArray();
            Assert.DoesNotContain(slides[1].Parts, pair => pair.RelationshipId == SharedRelationshipId);
            Assert.Single(slides[1].GetPartsOfType<EmbeddedObjectPart>());
            Assert.Single(slides[0].GetPartsOfType<EmbeddedObjectPart>().Single().GetParentParts());
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(result));
        }

        [Fact]
        public void CompressedEmbeddedOleObject_ImportsAndRemainsExactAcrossUnrelatedEdit() {
            byte[] storageBytes = CreateOleTestStorage("Compressed OLE");
            byte[] uncompressedBytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = created.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                using var storage = new MemoryStream(storageBytes,
                    writable: false);
                slide.AddOleObject(storage, "Package");
                uncompressedBytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            byte[] sourceBytes = ConvertOleStorageToCompressed(
                uncompressedBytes);
            LegacyPptDocument source = LegacyPptDocument.Load(
                sourceBytes);
            LegacyPptEmbeddedOleObject sourceOle = Assert.Single(
                source.OleObjects);
            Assert.True(sourceOle.WasCompressed);
            Assert.Equal(storageBytes, sourceOle.GetBytes());
            Assert.Equal(1, source.CreateImportReport()
                .CompressedEmbeddedOleObjectCount);

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes))
            using (PowerPointDocument imported =
                   PowerPointDocument.Load(input)) {
                LegacyPptWritePreflightReport exactPreflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.False(exactPreflight.CanWrite);
                Assert.Contains(exactPreflight.Findings, finding =>
                    finding.Code == "ppt-write-preserved-ole");
                Assert.Throws<NotSupportedException>(() =>
                    imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
                Assert.Equal(sourceBytes, imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    }));
                PowerPointOleObject ole = Assert.Single(
                    imported.Slides[0].OleObjects);
                ole.Left+= OfficeIMO.OfficeLength.Emus(15875L);
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(
                savedBytes);
            LegacyPptEmbeddedOleObject savedOle = Assert.Single(
                saved.OleObjects);
            Assert.True(savedOle.WasCompressed);
            Assert.Equal(storageBytes, savedOle.GetBytes());
            Assert.Equal(source.Package.PersistObjects[sourceOle.PersistId]
                    .RecordBytes,
                saved.Package.PersistObjects[savedOle.PersistId]
                    .RecordBytes);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    source.Package.DocumentStream.Length)
                .SequenceEqual(source.Package.DocumentStream));
        }

        [Fact]
        public void FeatureReport_ReportsReferencedEmbeddedOleAsEditable() {
            byte[] storageBytes = CreateOleTestStorage("Feature report");
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);
            using var storage = new MemoryStream(storageBytes,
                writable: false);
            slide.AddOleObject(storage, "Package");

            PowerPointFeatureReport report = presentation.InspectFeatures();
            PowerPointFeatureFinding finding = Assert.Single(
                report.FindFeatures("Embedded OLE objects"));
            Assert.Equal(OfficeFeatureSupportLevel.Editable,
                finding.SupportLevel);
            Assert.Equal(1, finding.Count);
            Assert.Empty(report.FindFeatures("Embedded packages"));
            report.EnsureNoAdvancedFeatures();
        }

        [Fact]
        public void CapabilityContract_ReportsEmbeddedOleParity() {
            LegacyPptCapability capability = LegacyPptCapabilityCatalog.Get(
                LegacyPptFeature.EmbeddedOle);

            Assert.Equal(LegacyPptCapabilityState.Native,
                capability.ImportToEditableModel);
            Assert.Equal(LegacyPptCapabilityState.Native,
                capability.NewBinaryWrite);
            Assert.Equal(LegacyPptCapabilityState.Preserved,
                capability.BinaryRoundTrip);
            Assert.Equal(LegacyPptCapabilityState.Native,
                capability.PptxToBinary);
            Assert.Contains("compressed or uncompressed", capability.Note);
            Assert.Contains("preview images", capability.Note);
            Assert.Contains("loss-blocked", capability.Note);
        }

        [Fact]
        public void DesktopReferenceLaneTreatsSkippedVisibleOleObjectAsExpectedContent() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.SlideSize.SetSize(OfficeIMO.OfficeLength.Points(640),OfficeIMO.OfficeLength.Points(360));
            PowerPointSlide slide = presentation.AddSlide();
            using var storage = new MemoryStream(
                CreateOleTestStorage("Desktop reference OLE"),
                writable: false);
            PowerPointOleObject ole = slide.AddOleObject(storage, "Package");

            OfficeImageExportResult rendered = slide.ToImage(
                OfficeImageExportFormat.Png);
            Assert.Contains(rendered.Diagnostics, diagnostic =>
                diagnostic.Code
                    == PowerPointImageExportDiagnosticCodes.UnsupportedShape
                && diagnostic.Message.Contains("OLE object",
                    StringComparison.OrdinalIgnoreCase));
            Assert.True(PowerPointDesktopReferenceRenderer
                .HasExpectedVisibleContent(presentation, slide));

            ole.Left= OfficeIMO.OfficeLength.Points(700);
            Assert.False(PowerPointDesktopReferenceRenderer
                .HasExpectedVisibleContent(presentation, slide));
        }

        private static byte[] CreateOleTestStorage(string contents) {
            using var output = new MemoryStream();
            using (RootStorage root = RootStorage.Create(output,
                       CfbVersion.V3, StorageModeFlags.LeaveOpen)) {
                byte[] bytes = System.Text.Encoding.UTF8.GetBytes(contents);
                using (CfbStream native = root.CreateStream(
                           "\u0001Ole10Native")) {
                    native.Write(bytes, 0, bytes.Length);
                }
                using (CfbStream stream = root.CreateStream("CONTENTS")) {
                    stream.Write(bytes, 0, bytes.Length);
                }
            }
            return output.ToArray();
        }

        private static byte[] ConvertOleStorageToCompressed(
            byte[] sourceBytes) {
            LegacyPptDocument source = LegacyPptDocument.Load(
                sourceBytes);
            LegacyPptEmbeddedOleObject ole = Assert.Single(
                source.OleObjects);
            var persist = source.Package.PersistObjects[ole.PersistId];
            Assert.Equal(source.Package.PersistObjectOffsets.Values.Max(),
                persist.StreamOffset);

            byte[] compressed = CompressVbaZlib(ole.GetBytes());
            var payload = new byte[4 + compressed.Length];
            WriteVbaUInt32(payload, 0, checked((uint)ole.Length));
            Buffer.BlockCopy(compressed, 0, payload, 4,
                compressed.Length);
            byte[] storage = BuildVbaRecord(version: 0, instance: 1,
                type: 0x1011, payload);

            using var document = new MemoryStream();
            document.Write(source.Package.DocumentStream, 0,
                checked((int)persist.StreamOffset));
            document.Write(storage, 0, storage.Length);
            uint directoryOffset = checked((uint)document.Position);
            byte[] directory = BuildVbaPersistDirectory(
                source.Package.PersistObjectOffsets);
            document.Write(directory, 0, directory.Length);
            uint editOffset = checked((uint)document.Position);
            int oldEditOffset = checked((int)source.Package
                .CurrentEditOffset);
            int editLength = checked(8 + (int)ReadVbaUInt32(
                source.Package.DocumentStream, oldEditOffset + 4));
            var edit = new byte[editLength];
            Buffer.BlockCopy(source.Package.DocumentStream, oldEditOffset,
                edit, 0, edit.Length);
            WriteVbaUInt32(edit, 20, directoryOffset);
            document.Write(edit, 0, edit.Length);

            byte[] currentUser = (byte[])source.Package.CurrentUserStream
                .Clone();
            WriteVbaUInt32(currentUser, 16, editOffset);
            return source.Package.RewriteCompoundStreams(
                new Dictionary<string, byte[]>(
                    StringComparer.OrdinalIgnoreCase) {
                    ["PowerPoint Document"] = document.ToArray(),
                    ["Current User"] = currentUser
                });
        }
    }
}
