using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.OpenXml;
using System.Buffers.Binary;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointLegacyPptCommentTests {
        [Theory]
        [InlineData("Container", "ppt-comment-container")]
        [InlineData("Atom", "ppt-comment-atom")]
        [InlineData("Index", "ppt-comment-index")]
        [InlineData("DateTime", "ppt-comment-datetime")]
        [InlineData("String", "ppt-comment-string")]
        public void UnreadBinaryCommentIsReportedAsAnOmission(string malformedPart, string code) {
            byte[] bytes = CreatePresentationWithMalformedComment(malformedPart);

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            Assert.Empty(Assert.Single(legacy.Slides).Comments);
            LegacyPptImportReport report = legacy.CreateImportReport();
            OfficeDiagnostic omission = Assert.Single(report.Diagnostics,
                item => item.Code == code);
            Assert.Equal(OfficeConversionLossKind.Omission, omission.LossKind);
            Assert.ThrowsAny<OfficeConversionException>(report.ThrowIfLoss);
        }

        [Fact]
        public void NativeWriter_AuthorsAndProjectsClassicComments() {
            DateTime firstDate = new(2026, 7, 15, 10, 11, 12, 345, DateTimeKind.Utc);
            DateTime secondDate = new(2025, 12, 24, 8, 9, 10, 120, DateTimeKind.Utc);
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide firstSlide = source.AddSlide();
                PowerPointSlide secondSlide = source.AddSlide();
                AddAuthors(source,
                    (0U, "Alice Reviewer", "AR", 3U),
                    (1U, "Bob Reviewer", "BR", 7U));
                AddComment(firstSlide, 0U, 3U, "Unicode review: żółć ✓",
                    firstDate, 4486, 1342);
                AddComment(secondSlide, 1U, 7U, "Second review",
                    secondDate, -25, 9021);

                PptWritePreflightReport report = source.AnalyzeLegacyPptWrite();
                Assert.True(report.CanWrite, string.Join(Environment.NewLine, report.Findings));
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptComment first = Assert.Single(legacy.Slides[0].Comments);
            Assert.Equal(3, first.Index);
            Assert.Equal("Alice Reviewer", first.Author);
            Assert.Equal("AR", first.Initials);
            Assert.Equal("Unicode review: żółć ✓", first.Text);
            Assert.Equal(firstDate, first.CreatedAtUtc);
            Assert.Equal(4486, first.X);
            Assert.Equal(1342, first.Y);
            LegacyPptComment second = Assert.Single(legacy.Slides[1].Comments);
            Assert.Equal(secondDate, second.CreatedAtUtc);
            Assert.Equal(-25, second.X);
            Assert.Equal(9021, second.Y);
            LegacyPptImportReport importReport = legacy.CreateImportReport();
            Assert.Equal(2, importReport.CommentCount);
            Assert.Equal(2, importReport.CommentAuthorCount);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument.Load(input);
            PowerPointReviewReport review = projected.InspectReviewComments();
            Assert.Equal(2, review.ClassicCount);
            Assert.Contains(review.Comments, comment => comment.AuthorName == "Alice Reviewer"
                && comment.Text == "Unicode review: żółć ✓" && comment.X == OfficeLength.Points(4486 / 8D)
                && comment.Y == OfficeLength.Points(1342 / 8D) && comment.Created == firstDate);
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void ImportedClassicCommentEdit_AppendsPreservingRecord() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide();
                AddAuthors(source, (0U, "Original Author", "OA", 1U));
                AddComment(slide, 0U, 1U, "Original review",
                    new DateTime(2026, 7, 1, 7, 0, 0, DateTimeKind.Utc), 120, 240);
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);

            byte[] savedBytes;
            DateTime updatedDate = new(2026, 7, 15, 18, 30, 45, 678, DateTimeKind.Utc);
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                const int p = OfficeXmlNamespaces.PresentationML;
                PowerPointPartRef authors = PowerPointPackageFixture.ClassicAuthors(imported);
                var author = authors.Root.Child(p, "cmAuthor");
                author.SetAttribute("name", "Updated Author");
                author.SetAttribute("initials", "UA");
                author.SetUInt32Attribute("lastIdx", 9U);
                authors.MarkEdited();
                PowerPointPartRef comments = PowerPointPackageFixture.ClassicComments(imported.Slides[0]);
                var comment = comments.Root.Child(p, "cm");
                comment.SetUInt32Attribute("idx", 9U);
                comment.SetAttribute("dt", System.Xml.XmlConvert.ToString(updatedDate, System.Xml.XmlDateTimeSerializationMode.Utc));
                comment.Child(p, "text").SetInnerText("Updated review with a longer body");
                var position = comment.Child(p, "pos");
                position.SetInt64Attribute("x", 777);
                position.SetInt64Attribute("y", -333);
                comments.MarkEdited();

                PptWritePreflightReport report = imported.AnalyzeLegacyPptWrite();
                Assert.True(report.CanWrite, string.Join(Environment.NewLine, report.Findings));
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            LegacyPptComment commentResult = Assert.Single(Assert.Single(saved.Slides).Comments);
            Assert.Equal(9, commentResult.Index);
            Assert.Equal("Updated Author", commentResult.Author);
            Assert.Equal("UA", commentResult.Initials);
            Assert.Equal("Updated review with a longer body", commentResult.Text);
            Assert.Equal(updatedDate, commentResult.CreatedAtUtc);
            Assert.Equal(777, commentResult.X);
            Assert.Equal(-333, commentResult.Y);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        [Fact]
        public void ImportedClassicCommentAddAndRemove_AppendPreservingRecords() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                source.AddSlide();
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);

            byte[] withComment;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                AddAuthors(imported, (0U, "Added Author", "AA", 4U));
                AddComment(imported.Slides[0], 0U, 4U, "Added after import",
                    new DateTime(2026, 7, 15, 12, 0, 0, DateTimeKind.Utc), 500, 600);
                Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
                withComment = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument added = LegacyPptDocument.Load(withComment);
            Assert.Equal("Added after import", Assert.Single(added.Slides[0].Comments).Text);
            Assert.True(added.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            byte[] withoutComment;
            using (var input = new MemoryStream(withComment, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                DeleteFixtureCommentPart(imported.Slides[0].PartRef, PowerPointPackageFixture.ClassicCommentsType);
                DeleteFixtureCommentPart(imported.PresentationPartRef, PowerPointPackageFixture.ClassicAuthorsType);
                Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
                withoutComment = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument removed = LegacyPptDocument.Load(withoutComment);
            Assert.Empty(removed.Slides[0].Comments);
            Assert.True(removed.Package.DocumentStream.AsSpan(0,
                    added.Package.DocumentStream.Length)
                .SequenceEqual(added.Package.DocumentStream));
        }

        [Fact]
        public void NativeWriter_BlocksModernThreadedComments() {
            using PowerPointDocument source = PowerPointDocument.Create();
            source.AddSlide();
            AddFixtureCommentPart(source.PresentationPartRef, "/ppt/authors.xml",
                PowerPointPackageFixture.ModernAuthorsType, "application/vnd.ms-powerpoint.authors+xml",
                "<p188:authorLst xmlns:p188=\"http://schemas.microsoft.com/office/powerpoint/2018/8/main\" />");

            PptWritePreflightReport report = source.AnalyzeLegacyPptWrite();

            PptWriteFinding finding = Assert.Single(report.Findings,
                item => item.Code == "ppt-write-modern-comments");
            Assert.Contains("no native PowerPoint 97-2003 representation",
                finding.Description, StringComparison.Ordinal);
        }

        [Fact]
        public void NativeWriter_BlocksUnrepresentableClassicAuthorMetadata() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide();
            AddAuthors(source, (0U, "Author", "A", 1U));
            PowerPointPartRef authors = PowerPointPackageFixture.ClassicAuthors(source);
            authors.Root.Child(OfficeXmlNamespaces.PresentationML, "cmAuthor").SetUInt32Attribute("clrIdx", 4U);
            authors.MarkEdited();
            AddComment(slide, 0U, 1U, "Review",
                new DateTime(2026, 7, 15, 10, 0, 0, DateTimeKind.Utc), 10, 20);

            PptWritePreflightReport report = source.AnalyzeLegacyPptWrite();

            PptWriteFinding finding = Assert.Single(report.Findings,
                item => item.Code == "ppt-write-comments");
            Assert.Contains("color index", finding.Description, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void LegacyEncryption_LoadEncryptedPropagatesAggregateImportLimits() {
            const string password = "encrypted-limits";
            byte[] encryptedBytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                PowerPointSlide first = source.AddSlide();
                PowerPointSlide second = source.AddSlide();
                AddAuthors(source, (0U, "Reviewer", "R", 2U));
                AddComment(first, 0U, 1U, "First", DateTime.UtcNow,
                    10, 20);
                AddComment(second, 0U, 2U, "Second", DateTime.UtcNow,
                    20, 30);
                encryptedBytes = source.ToEncryptedBytes(password,
                    PowerPointFileFormat.Ppt);
            }
            using var input = new MemoryStream(encryptedBytes,
                writable: false);

            OfficeLimitExceededException exception = Assert.Throws<
                OfficeLimitExceededException>(() =>
                PowerPointDocument.LoadEncrypted(input, password,
                    new PowerPointLoadOptions {
                        LegacyPptImportOptions =
                            new LegacyPptImportOptions {
                                MaxCommentCount = 1
                            }
                    }));

            Assert.Equal("MaxCommentCount", exception.LimitName);

            Assert.Contains("comment count", exception.Message,
                StringComparison.OrdinalIgnoreCase);
        }

        private static byte[] CreatePresentationWithMalformedComment(string malformedPart) {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide();
                AddAuthors(source, (0U, "Author", "A", 0U));
                AddComment(slide, 0U, 0U, "Review", new DateTime(2026, 7, 15, 10, 0, 0, DateTimeKind.Utc), 100, 200);
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument original = LegacyPptDocument.Load(bytes);
            LegacyPptPersistObject persist = original.Package.PersistObjects[Assert.Single(original.Slides).PersistId];
            var options = new LegacyPptImportOptions();
            LegacyPptRecord slideRecord = LegacyPptRecordReader.ReadSingle(persist.RecordBytes, 0, options);
            LegacyPptRecord dataBlob = Assert.Single(slideRecord.DescendantsAndSelf(), item => item.Type == 0x138B);
            LegacyPptRecord comment = Assert.Single(LegacyPptRecordReader.ReadSequence(
                dataBlob.CopyRecordBytes(), 8, dataBlob.PayloadLength, options), item => item.Type == 0x2EE0);
            LegacyPptRecord atom = Assert.Single(comment.Children, item => item.Type == 0x2EE1);
            byte[] documentStream = (byte[])original.Package.DocumentStream.Clone();
            int offset = checked((int)persist.StreamOffset + dataBlob.Offset);
            switch (malformedPart) {
                case "Container":
                    documentStream[offset + comment.Offset] &= 0xF0;
                    break;
                case "Atom":
                    documentStream[offset + atom.Offset] |= 0x01;
                    break;
                case "Index":
                    BinaryPrimitives.WriteInt32LittleEndian(documentStream.AsSpan(offset + atom.PayloadOffset, 4), -1);
                    break;
                case "DateTime":
                    BinaryPrimitives.WriteUInt16LittleEndian(documentStream.AsSpan(offset + atom.PayloadOffset + 6, 2), 13);
                    break;
                case "String":
                    LegacyPptRecord author = Assert.Single(comment.Children, item => item.Type == 0x0FBA && item.Instance == 0);
                    documentStream[offset + author.Offset] |= 0x01;
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(malformedPart));
            }
            return original.Package.RewriteCompoundStreams(new Dictionary<string, byte[]> {
                ["PowerPoint Document"] = documentStream
            });
        }

        private static void AddAuthors(PowerPointDocument presentation,
            params (uint Id, string Name, string Initials, uint LastIndex)[] authors) {
            var authorsXml = new CommentAuthorList(authors.Select(author =>
                new CommentAuthor {
                    Id = author.Id,
                    Name = author.Name,
                    Initials = author.Initials,
                    LastIndex = author.LastIndex,
                    ColorIndex = author.Id
                }));
            AddFixtureCommentPart(presentation.PresentationPartRef, "/ppt/commentAuthors.xml",
                PowerPointPackageFixture.ClassicAuthorsType,
                "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml",
                authorsXml.OuterXml);
        }

        private static void AddComment(PowerPointSlide slide, uint authorId, uint index,
            string text, DateTime created, long x, long y) {
            var comments = new CommentList(new Comment(
                new Position { X = x, Y = y }, new Text(text)) {
                AuthorId = authorId,
                Index = index,
                DateTime = created
            });
            AddFixtureCommentPart(slide.PartRef, "/ppt/comments/comment" + (slide.Index + 1) + ".xml",
                PowerPointPackageFixture.ClassicCommentsType,
                "application/vnd.openxmlformats-officedocument.presentationml.comments+xml", comments.OuterXml);
        }

        private static void AddFixtureCommentPart(PowerPointPartRef owner, string name, string relationshipType,
            string contentType, string xml) {
            OfficeOpcEditablePackage package = owner.Document!.EditablePackage!;
            package.CreateBinaryPart(name, contentType, Encoding.UTF8.GetBytes(xml));
            package.AddRelationship(owner.Name, relationshipType, name);
            owner.Document!.InvalidatePackageRelationships();
            owner.MarkEdited();
        }

        private static void DeleteFixtureCommentPart(PowerPointPartRef owner, string relationshipType) {
            PowerPointPartRef part = owner.RelatedPart(relationshipType);
            Assert.False(part.IsNone);
            string relationship = owner.RelationshipIdOf(part, relationshipType)!;
            owner.RemoveRelationshipIfUnused(relationship, default, deleteDetachedGraph: true);
        }

    }
}
