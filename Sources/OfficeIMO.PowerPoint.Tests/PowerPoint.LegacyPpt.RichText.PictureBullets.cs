using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using DocumentFormat.OpenXml.Packaging;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        private static string PictureBulletFixturePath => Path.Combine(
            AppContext.BaseDirectory, "Documents", "LegacyPptCorpus",
            "apache-poi-testdata", "bug61881.ppt");


        [Fact]
        public void FreshPictureBullet_IsWrittenAsPpt9CollectionAndReference() {
            byte[] image = OfficePngWriter.Encode(new OfficeRasterImage(
                4, 4, OfficeColor.FromRgb(20, 120, 220)));
            byte[] binary;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                PowerPointTextBox textBox = slide.AddTextBox(
                    "Picture bullet");
                string relationshipId = PowerPointPackageFixture.AddFixtureImage(slide.PartRef, image);
                Assert.Single(textBox.Paragraphs).SetFixtureParagraphProperties(new A.ParagraphProperties(
                    new A.PictureBullet(new A.Blip { Embed = relationshipId })));

                PptWritePreflightReport preflight = source
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                binary = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(
                binary);
            Assert.Empty(legacy.BlipStoreEntries);
            LegacyPptPictureBullet pictureBullet = Assert.Single(
                legacy.PictureBullets);
            Assert.Equal((ushort)0, pictureBullet.Index);
            Assert.Equal("image/png", pictureBullet.ContentType);
            Assert.Equal(image, pictureBullet.ImageBytes);
            LegacyPptParagraphRun run = Assert.Single(Assert.Single(
                    Assert.Single(legacy.Slides).Shapes).TextBody
                .ParagraphRuns);
            Assert.Equal((ushort)0, run.BulletPictureReference);
            Assert.Same(pictureBullet, run.PictureBullet);
            Assert.True(run.HasBullet);

            OfficeLimitExceededException budgetException = Assert.Throws<
                OfficeLimitExceededException>(() => LegacyPptDocument.Load(
                    binary, new LegacyPptImportOptions {
                        MaxDecodedStorageBytes = image.Length - 1
                    }));
            Assert.Equal("MaxDecodedStorageBytes", budgetException.LimitName);
            Assert.Contains("aggregate decoded embedded-storage",
                budgetException.Message,
                StringComparison.OrdinalIgnoreCase);

            using var binaryStream = new MemoryStream(binary,
                writable: false);
            using PowerPointDocument projected =
                PowerPointDocument.Load(binaryStream);
            Assert.Single(PowerPointPackageFixture.ReadSlideMarkup(projected.Slides[0])
                .Descendants<A.PictureBullet>());
        }

        [Fact]
        public void ApachePoiPictureBullet_IsDecodedAndProjectedNatively() {
            LegacyPptDocument source = LegacyPptDocument.Load(
                PictureBulletFixturePath);
            LegacyPptPictureBullet pictureBullet = Assert.Single(
                source.PictureBullets);
            Assert.Equal((ushort)0, pictureBullet.Index);
            Assert.Equal((byte)0x06, pictureBullet.PreferredBlipType);
            Assert.Equal("image/png", pictureBullet.ContentType);
            Assert.Equal(225, pictureBullet.ImageBytes.Length);
            Assert.False(pictureBullet.IsPayloadTruncated);
            Assert.True(pictureBullet.HasImportableImage);
            Assert.Equal(1, source.CreateImportReport()
                .PictureBulletCount);
            LegacyPptParagraphRun paragraph = Assert.Single(source.Slides
                .SelectMany(slide => slide.Shapes)
                .SelectMany(shape => shape.TextBody.ParagraphRuns),
                run => run.BulletPictureReference == 0);
            Assert.Same(pictureBullet, paragraph.PictureBullet);
            Assert.False(paragraph.HasUnprojectedFormatting);

            using PowerPointDocument projected =
                PowerPointDocument.LoadLegacyPpt(PictureBulletFixturePath);
            var projectedBullets = projected.Slides
                .SelectMany(slide => PowerPointPackageFixture.ReadSlideMarkup(slide)
                    .Descendants<A.PictureBullet>()
                    .Select(bullet => (slide.PartRef, Bullet: bullet)))
                .ToArray();
            Assert.Equal(2, projectedBullets.Length);
            var projectedBullet = projectedBullets[0];
            PowerPointPartRef slidePart = projectedBullet.PartRef;
            A.PictureBullet nativeBullet = projectedBullet.Bullet;
            A.Blip blip = Assert.Single(nativeBullet.Elements<A.Blip>());
            Assert.True(slidePart.TryGetRelationship(blip.Embed!.Value!, out var image));
            Assert.Equal("image/png", image.TargetPart.ContentType);
            Assert.Equal(pictureBullet.ImageBytes, image.TargetPart.ReadBytes());
            Assert.Single(projectedBullets.Select(item => item.Bullet
                .GetFirstChild<A.Blip>()!.Embed!.Value).Distinct());
        }

        [Fact]
        public void TruncatedMetafilePictureBullet_IsClassifiedAndNotProjected() {
            byte[] emf = CreatePictureBulletEmf();
            byte[] binary;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                PowerPointTextBox textBox = slide.AddTextBox(
                    "Metafile picture bullet");
                const string imageName = "/ppt/media/fixture-picture-bullet.emf";
                source.EditablePackage!.CreateBinaryPart(imageName, "image/x-emf", emf);
                string relationshipId = source.EditablePackage.AddRelationship(slide.PartRef.Name,
                    OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image", imageName);
                Assert.Single(textBox.Paragraphs).SetFixtureParagraphProperties(new A.ParagraphProperties(
                    new A.PictureBullet(new A.Blip { Embed = relationshipId })));
                binary = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument generated =
                LegacyPptDocument.Load(binary);
            byte[] document = (byte[])generated.Package.DocumentStream
                .Clone();
            LegacyPptRecord root = LegacyPptRecordReader.ReadSingle(
                document, checked((int)generated.Package
                    .PersistObjectOffsets[
                        generated.Package.DocumentPersistId]),
                new LegacyPptImportOptions());
            LegacyPptRecord entity = Assert.Single(root
                .DescendantsAndSelf()
                .Where(record => record.Type == 0x138B)
                .SelectMany(blob => LegacyPptRecordReader.ReadSequence(
                    document, blob.PayloadOffset, blob.PayloadLength,
                    new LegacyPptImportOptions()))
                .SelectMany(record => record.DescendantsAndSelf()),
                record => record.Type == 0x07F9);
            const int BlipRecordHeaderLength = 8;
            const int MetafileUidLength = 16;
            const int MetafileStoredSizeOffset = 28;
            int storedSizeOffset = entity.PayloadOffset + 2
                + BlipRecordHeaderLength + MetafileUidLength
                + MetafileStoredSizeOffset;
            WriteUInt32(document, storedSizeOffset, uint.MaxValue);
            byte[] truncatedBytes = generated.Package
                .RewriteCompoundStreams(
                    new Dictionary<string, byte[]> {
                        ["PowerPoint Document"] = document
                    });

            LegacyPptDocument truncated =
                LegacyPptDocument.Load(truncatedBytes);
            LegacyPptPictureBullet bullet = Assert.Single(
                truncated.PictureBullets);

            Assert.True(bullet.IsPayloadTruncated);
            Assert.Empty(bullet.ImageBytes);
            Assert.False(bullet.HasImportableImage);
            Assert.Contains(truncated.Diagnostics, diagnostic =>
                diagnostic.Code
                == "ppt-picture-bullet-blip-truncated");
            using var input = new MemoryStream(truncatedBytes,
                writable: false);
            using PowerPointDocument projected =
                PowerPointDocument.Load(input);
            Assert.Empty(PowerPointPackageFixture.ReadSlideMarkup(projected.Slides[0])
                .Descendants<A.PictureBullet>());

            // The dropped bullet image is a load loss: reported by default, refused under LossPolicy.Fail.
            var reports = new List<OfficeConversionReport>();
            using (PowerPointDocument.Load(new MemoryStream(truncatedBytes, writable: false),
                       new PowerPointLoadOptions { OnReport = reports.Add })) { }
            Assert.True(Assert.Single(reports).HasLoss);
            Assert.Throws<OfficeConversionException>(() => PowerPointDocument.Load(
                new MemoryStream(truncatedBytes, writable: false),
                new PowerPointLoadOptions { LossPolicy = OfficeLossPolicy.Fail }));
        }

        [Fact]
        public void ImportedPictureBullet_AddChangeAndRemove_AppendPreservingRecords() {
            byte[] sourceBytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                source.AddSlide(PowerPointSlideLayoutType.Blank)
                    .AddTextBox("Editable picture bullet");
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);
            byte[] addedImage = OfficePngWriter.Encode(
                new OfficeRasterImage(4, 4,
                    OfficeColor.FromRgb(30, 150, 90)));
            byte[] addedBytes;
            using (var input = new MemoryStream(sourceBytes,
                       writable: false))
            using (PowerPointDocument imported =
                   PowerPointDocument.Load(input)) {
                PowerPointSlide slide = imported.Slides[0];
                string relationshipId = PowerPointPackageFixture.AddFixtureImage(slide.PartRef, addedImage);
                var paragraph = Assert.Single(Assert.Single(slide.TextBoxes).Paragraphs);
                paragraph.SetFixtureParagraphProperties(new A.ParagraphProperties(
                    new A.PictureBullet(new A.Blip { Embed = relationshipId })));

                PptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                addedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument added = LegacyPptDocument.Load(
                addedBytes);
            Assert.Equal(addedImage,
                Assert.Single(added.PictureBullets).ImageBytes);
            Assert.True(Assert.Single(Assert.Single(added.Slides).Shapes)
                .TextBody.ParagraphRuns.Single().HasBullet);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                added.Package.UserEdits.Count);
            Assert.True(added.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            byte[] changedImage = OfficePngWriter.Encode(
                new OfficeRasterImage(5, 3,
                    OfficeColor.FromRgb(180, 60, 40)));
            byte[] changedBytes;
            using (var input = new MemoryStream(addedBytes,
                       writable: false))
            using (PowerPointDocument imported =
                   PowerPointDocument.Load(input)) {
                PowerPointSlide slide = imported.Slides[0];
                A.Blip blip = Assert.Single(PowerPointPackageFixture.ReadSlideMarkup(slide).Descendants<A.PictureBullet>())
                    .GetFirstChild<A.Blip>()!;
                Assert.True(slide.PartRef.TryGetRelationship(blip.Embed!.Value!, out var image));
                image.TargetPart.ReplaceBytes(changedImage);
                Assert.Single(slide.TextBoxes).Text = "Changed together with its picture";

                Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
                changedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument changed = LegacyPptDocument.Load(
                changedBytes);
            Assert.Equal(changedImage,
                Assert.Single(changed.PictureBullets).ImageBytes);
            Assert.Same(Assert.Single(changed.PictureBullets), Assert.Single(Assert.Single(changed.Slides).Shapes)
                .TextBody.ParagraphRuns.Single().PictureBullet);
            Assert.Equal(added.Package.UserEdits.Count + 1,
                changed.Package.UserEdits.Count);
            Assert.True(changed.Package.DocumentStream.AsSpan(0,
                    added.Package.DocumentStream.Length)
                .SequenceEqual(added.Package.DocumentStream));

            byte[] removedBytes;
            using (var input = new MemoryStream(changedBytes,
                       writable: false))
            using (PowerPointDocument imported =
                   PowerPointDocument.Load(input)) {
                const int a = OfficeXmlNamespaces.DrawingML;
                PowerPointPartRef slidePart = imported.Slides[0].PartRef;
                OfficeXmlNode bullet = Assert.Single(slidePart.Root.ContentDescendants(a, "buBlip"));
                bullet.Parent.InsertBefore(PowerPointPackageFixture.ReadNode(new A.NoBullet()), bullet);
                bullet.Remove();
                slidePart.MarkEdited();

                Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
                removedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument removed = LegacyPptDocument.Load(
                removedBytes);
            Assert.Empty(removed.PictureBullets);
            Assert.False(Assert.Single(Assert.Single(removed.Slides).Shapes)
                .TextBody.ParagraphRuns.Single().HasBullet);
            Assert.Equal(changed.Package.UserEdits.Count + 1,
                removed.Package.UserEdits.Count);
            Assert.True(removed.Package.DocumentStream.AsSpan(0,
                    changed.Package.DocumentStream.Length)
                .SequenceEqual(changed.Package.DocumentStream));
        }

        private static byte[] CreatePictureBulletEmf() {
            var result = new byte[108];
            WriteUInt32(result, 0, 1U);
            WriteUInt32(result, 4, 88U);
            WriteUInt32(result, 16, 100U);
            WriteUInt32(result, 20, 100U);
            WriteUInt32(result, 32, 2540U);
            WriteUInt32(result, 36, 2540U);
            WriteUInt32(result, 40, 0x464D4520U);
            WriteUInt32(result, 44, 0x00010000U);
            WriteUInt32(result, 48, checked((uint)result.Length));
            WriteUInt32(result, 52, 2U);
            result[56] = 1;
            WriteUInt32(result, 72, 100U);
            WriteUInt32(result, 76, 100U);
            WriteUInt32(result, 80, 25U);
            WriteUInt32(result, 84, 25U);
            WriteUInt32(result, 88, 14U);
            WriteUInt32(result, 92, 20U);
            WriteUInt32(result, 104, 20U);
            return result;
        }

    }
}
