using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.PowerPoint.LegacyPpt;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using P188 = DocumentFormat.OpenXml.Office2021.PowerPoint.Comment;

namespace OfficeIMO.Tests {
    public class PowerPointReviewCommentMutationTests {
        [Fact]
        public void ClassicCommentReadsIgnoreExtensionDecoysAndKeepHeldCommentsEditable() {
            const int p = OfficeXmlNamespaces.PresentationML;
            const int noNamespace = OfficeXmlNamespaces.None;
            var created = new DateTime(2026, 8, 1, 7, 30, 0, DateTimeKind.Utc);
            var reviewer = new PowerPointCommentAuthor("Review author", "RA");
            using var original = PowerPointDocument.Create();
            PowerPointSlide first = original.AddSlide();
            original.AddSlide();
            original.AddClassicComment(first, reviewer, "First review", created: created);
            original.AddClassicComment(first, reviewer, "Review text", global::OfficeIMO.OfficeLength.Points(-12),
                global::OfficeIMO.OfficeLength.Points(43), created);

            byte[] originalBytes = original.ToBytes();
            using var input = OfficeOpcPackage.Open(new MemoryStream(originalBytes, writable: false));
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(originalBytes, writable: false));
            string main = input.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string slide = input.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
            string comments = input.GetRelatedPartName(slide, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments")!;
            string authors = input.GetRelatedPartName(main, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "commentAuthors")!;
            OfficeXmlTree commentTree = package.GetXml(comments);
            int firstComment = commentTree.FindChild(commentTree.Root, p, "cm");
            int heldComment = commentTree.FindNextSibling(firstComment, p, "cm");
            commentTree.SetAttribute(heldComment, noNamespace, "dt", "2026-08-01T09:30:00+02:00");
            int extension = AddExtension(commentTree);
            int fake = PowerPointDocument.Append(commentTree, extension, p, "cm");
            commentTree.SetAttribute(fake, noNamespace, "idx", "99");

            OfficeXmlTree authorTree = package.GetXml(authors);
            int realAuthor = authorTree.FindChild(authorTree.Root, p, "cmAuthor");
            extension = AddExtension(authorTree, realAuthor);
            fake = PowerPointDocument.Append(authorTree, extension, p, "cmAuthor");
            authorTree.SetAttribute(fake, noNamespace, "id", "0");
            authorTree.SetAttribute(fake, noNamespace, "name", "Extension author");

            using var bytes = new MemoryStream();
            package.Save(bytes);
            bytes.Position = 0;
            using var presentation = PowerPointDocument.Load(bytes);
            PowerPointSlide slideWrapper = presentation.Slides[0];
            IReadOnlyList<PowerPointClassicComment> commentsOnFirstSlide = presentation.GetClassicComments(slideWrapper);
            Assert.Equal(2, commentsOnFirstSlide.Count);
            PowerPointClassicComment held = commentsOnFirstSlide[1];
            Assert.Empty(presentation.GetClassicComments(presentation.Slides[1]));
            Assert.Equal(2U, held.Index);
            Assert.Equal(reviewer.Name, held.Author.Name);
            Assert.Equal(reviewer.Initials, held.Author.Initials);
            Assert.Equal("Review text", held.Text);
            Assert.Equal(created, held.Created);
            Assert.Equal(DateTimeKind.Utc, held.Created!.Value.Kind);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(-12), held.X);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(43), held.Y);

            presentation.AddModernComment(presentation.Slides[1], reviewer, "Study note", created: created);
            held.Text = "Edited text";
            using var saved = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes(), writable: false));
            Assert.Equal(new[] { "First review", "Edited text" }, saved.GetClassicComments(saved.Slides[0]).Select(item => item.Text));
            commentsOnFirstSlide[0].Remove();
            Assert.Equal("Edited text", held.Text);
            held.Remove();
            Assert.Throws<InvalidOperationException>(() => held.Text);

            static int AddExtension(OfficeXmlTree tree, int before = OfficeXmlTree.NoNode) {
                int list = tree.CreateElement(p, "extLst");
                tree.InsertBefore(tree.Root, list, before);
                int extension = PowerPointDocument.Append(tree, list, p, "ext");
                tree.SetAttribute(extension, noNamespace, "uri", "{0A92CB42-753C-4A28-9FA6-E583278CAB90}");
                return extension;
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ClassicCommentReadsPreserveSdkValueSemanticsForUnusualMarkup(bool splitText) {
            using var original = PowerPointDocument.Create();
            PowerPointSlide slide = original.AddSlide();
            original.AddClassicComment(slide, new PowerPointCommentAuthor("Reviewer"), "Original text");
            byte[] input = original.ToBytes();
            using var package = OfficeOpcPackage.Open(new MemoryStream(input, writable: false));
            string main = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string slidePart = package.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
            string commentPart = package.GetRelatedPartName(slidePart, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments")!;
            using var part = package.ReadPart(commentPart);
            using var stream = new MemoryStream(part.Array, 0, part.Length, writable: false);
            XDocument xml = XDocument.Load(stream);
            XNamespace p = xml.Root!.Name.Namespace;
            XElement comment = xml.Root.Element(p + "cm")!;
            if (splitText) {
                comment.Element(p + "text")!.ReplaceNodes(new XText("First"), new XCData("Middle"), new XText("Last"));
            } else {
                comment.SetAttributeValue("idx", string.Empty);
            }
            using var edit = OfficeOpcEditablePackage.Open(new MemoryStream(input, writable: false));
            byte[] changedPart = Encoding.UTF8.GetBytes(xml.ToString(SaveOptions.DisableFormatting));
            edit.ReplacePart(commentPart, changedPart, changedPart.Length);
            using var changed = new MemoryStream();
            edit.Save(changed);
            byte[] source = changed.ToArray();

            using var expected = PresentationDocument.Open(new MemoryStream(source, writable: false), false);
            P.Comment reference = ReadSdkComment(expected);
            using var actual = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            PowerPointClassicComment result = Assert.Single(actual.GetClassicComments(actual.Slides[0]));
            if (splitText) {
                Assert.Equal(reference.Text!.Text, result.Text);
            } else {
                Exception error = Assert.ThrowsAny<Exception>(() => reference.Index!.Value);
                Assert.IsType(error.GetType(), Record.Exception(() => result.Index));
            }
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void ClassicCommentReadsPreserveSdkBehaviorForUnusualRelationships(bool interleaved) {
            using var original = PowerPointDocument.Create();
            PowerPointSlide slide = original.AddSlide();
            slide.AddTextBox("Before extraction");
            original.AddClassicComment(slide, new PowerPointCommentAuthor("Reviewer"), "Review text");
            byte[] input = original.ToBytes();
            using var package = OfficeOpcPackage.Open(new MemoryStream(input, writable: false));
            string main = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string slidePart = package.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(slidePart);
            byte[] source = interleaved
                ? MakeInterleavedCommentRelationships(input, relationshipsPart)
                : MakeNullCommentRelationship(input, package, slidePart, relationshipsPart);

            using var expected = PresentationDocument.Open(new MemoryStream(source, writable: false), false);
            string[] reference = expected.PresentationPart!.SlideParts.Single().SlideCommentsPart?.CommentList?
                .Elements<P.Comment>().Select(comment => comment.Text!.Text).ToArray() ?? Array.Empty<string>();
            using var actual = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            if (interleaved) {
                Assert.Equal(1, actual.ReplaceAll("Before extraction", "After extraction"));
                Assert.NotEmpty(actual.ExtractMarkdownChunks().ToArray());
            }
            Assert.Equal(reference, actual.GetClassicComments(actual.Slides[0]).Select(comment => comment.Text));
        }

        [Fact]
        public void ClassicCommentsAddedToAnInterleavedSlideAreReadableAndSurviveReopen() {
            using var original = PowerPointDocument.Create();
            PowerPointSlide slide = original.AddSlide();
            var reviewer = new PowerPointCommentAuthor("Reviewer");
            original.AddClassicComment(slide, reviewer, "Original comment");
            byte[] input = original.ToBytes();
            using var package = OfficeOpcPackage.Open(new MemoryStream(input, writable: false));
            string main = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string slidePart = package.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
            byte[] source = MakeInterleavedCommentRelationships(input, OfficeOpcPartNames.GetRelationshipsPartName(slidePart));

            using var document = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            PowerPointSlide loadedSlide = document.Slides[0];
            document.AddClassicComment(loadedSlide, reviewer, "Added comment");
            string[] expected = { "Original comment", "Added comment" };
            Assert.Equal(expected, document.GetClassicComments(loadedSlide).Select(comment => comment.Text));

            using var reopened = PowerPointDocument.Load(new MemoryStream(document.ToBytes(), writable: false));
            Assert.Equal(expected, reopened.GetClassicComments(reopened.Slides[0]).Select(comment => comment.Text));
        }

        private static byte[] MakeInterleavedCommentRelationships(byte[] input, string relationshipsPart) {
            using var output = new MemoryStream();
            output.Write(input, 0, input.Length);
            output.Position = 0;
            using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
                string partName = relationshipsPart.TrimStart('/');
                ZipArchiveEntry entry = archive.GetEntry(partName)!;
                using var contents = new MemoryStream();
                using (Stream source = entry.Open()) source.CopyTo(contents);
                entry.Delete();

                byte[] data = contents.ToArray();
                int middle = data.Length / 2;
                using (Stream first = archive.CreateEntry(partName + "/[0].piece").Open())
                    first.Write(data, 0, middle);
                using (Stream last = archive.CreateEntry(partName + "/[1].last.piece").Open())
                    last.Write(data, middle, data.Length - middle);
            }
            return output.ToArray();
        }

        private static byte[] MakeNullCommentRelationship(byte[] input, OfficeOpcPackage package, string slidePart, string relationshipsPart) {
            const string type = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments";
            const string target = "Null";
            string partName = package.GetRelatedPartName(slidePart, type)!;
            using var content = package.ReadPart(partName);
            using var edit = OfficeOpcEditablePackage.Open(new MemoryStream(input, writable: false));
            edit.CreateBinaryPart(slidePart.Substring(0, slidePart.LastIndexOf('/') + 1) + target,
                package.GetContentType(partName), content.Array.Take(content.Length).ToArray());
            OfficeXmlTree relationships = edit.GetXml(relationshipsPart);
            const int ns = OfficeXmlNamespaces.PackageRelationships;
            int edge = relationships.FindChild(relationships.Root, ns, "Relationship");
            while (edge != OfficeXmlTree.NoNode && relationships.GetAttribute(edge, OfficeXmlNamespaces.None, "Type") != type) {
                edge = relationships.FindNextSibling(edge, ns, "Relationship");
            }
            Assert.NotEqual(OfficeXmlTree.NoNode, edge);
            relationships.SetAttribute(edge, OfficeXmlNamespaces.None, "Target", target);
            using var output = new MemoryStream();
            edit.Save(output);
            return output.ToArray();
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ClassicCommentFieldEditsPersistAndKeepLookalikesInExtensions(bool omitPosition) {
            const int ns = OfficeXmlNamespaces.PresentationML;
            const int attributes = OfficeXmlNamespaces.None;
            var before = new DateTime(2026, 4, 18, 12, 30, 0, DateTimeKind.Utc);
            var after = before.AddDays(2);
            var x = global::OfficeIMO.OfficeLength.Points(-20);
            var y = global::OfficeIMO.OfficeLength.Points(45);
            using var original = PowerPointDocument.Create();
            PowerPointSlide slide = original.AddSlide();
            original.AddClassicComment(slide, new PowerPointCommentAuthor("Reviewer"), "Before edit",
                global::OfficeIMO.OfficeLength.Points(12), global::OfficeIMO.OfficeLength.Points(30), before);

            byte[] seed = original.ToBytes();
            using var parts = OfficeOpcPackage.Open(new MemoryStream(seed, writable: false));
            string main = parts.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string slidePart = parts.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
            string commentPart = parts.GetRelatedPartName(slidePart, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments")!;
            using var edit = OfficeOpcEditablePackage.Open(new MemoryStream(seed, writable: false));
            OfficeXmlTree tree = edit.GetXml(commentPart);
            int commentNode = tree.FindChild(tree.Root, ns, "cm");
            if (omitPosition) tree.Remove(tree.FindChild(commentNode, ns, "pos"));
            int extensions = PowerPointDocument.Append(tree, commentNode, ns, "extLst");
            int extension = PowerPointDocument.Append(tree, extensions, ns, "ext");
            tree.SetAttribute(extension, attributes, "uri", "{D42B21E1-DEF6-4495-A835-4E14F68E42B7}");
            int decoyText = PowerPointDocument.Append(tree, extension, ns, "text");
            int decoyPosition = PowerPointDocument.Append(tree, extension, ns, "pos");
            tree.SetInnerText(decoyText, "Extension text");
            tree.SetAttribute(decoyPosition, attributes, "x", "1234");
            using var modified = new MemoryStream();
            edit.Save(modified);
            byte[] source = modified.ToArray();

            using var reference = EditableFixture(source);
            using (PresentationDocument package = PresentationDocument.Open(reference, true)) {
                P.Comment comment = ReadSdkComment(package);
                comment.Text = new P.Text("Revised review\nSecond line.");
                if (comment.Position == null) comment.InsertAt(new P.Position { X = 0L, Y = 0L }, 0);
                comment.Position!.X = 8L * (long)x.ToPoints();
                if (!omitPosition) comment.Position.Y = 8L * (long)y.ToPoints();
                comment.DateTime = after;
            }

            using var actual = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            PowerPointClassicComment held = Assert.Single(actual.GetClassicComments(actual.Slides[0]));
            Apply(held);
            Assert.Equal("Revised review\nSecond line.", held.Text);
            Assert.Equal(x, held.X);
            Assert.Equal(omitPosition ? global::OfficeIMO.OfficeLength.Zero : y, held.Y);
            Assert.Equal(after, held.Created);
            byte[] saved = actual.ToBytes();

            XElement expected = ReadClassicCommentPart(reference.ToArray(), commentPart);
            XElement reopened = ReadClassicCommentPart(saved, commentPart);
            XNamespace p = reopened.Name.Namespace;
            Assert.Equal((string?)expected.Attribute("dt"), (string?)reopened.Attribute("dt"));
            Assert.True(XNode.DeepEquals(expected.Element(p + "pos"), reopened.Element(p + "pos")));
            Assert.Equal(expected.Element(p + "text")!.Value, reopened.Element(p + "text")!.Value);
            XElement retained = reopened.Element(p + "extLst")!.Element(p + "ext")!;
            Assert.Equal("Extension text", retained.Element(p + "text")!.Value);
            Assert.Equal("1234", (string?)retained.Element(p + "pos")!.Attribute("x"));

            void Apply(PowerPointClassicComment item) {
                item.Text = "Revised review\nSecond line.";
                item.X = x;
                if (!omitPosition) item.Y = y;
                item.Created = after;
            }

        }

        [Fact]
        public void ClassicCommentNonUtcAssignmentRetainsTheOriginalDateTimeKindUntilSave() {
            using var original = PowerPointDocument.Create();
            PowerPointSlide slide = original.AddSlide();
            original.AddClassicComment(slide, new PowerPointCommentAuthor("Reviewer"), "Review");
            using var loaded = PowerPointDocument.Load(new MemoryStream(original.ToBytes(), writable: false));
            PowerPointClassicComment comment = Assert.Single(loaded.GetClassicComments(loaded.Slides[0]));
            var value = new DateTime(2026, 4, 18, 12, 30, 0, DateTimeKind.Unspecified);
            comment.Created = value;
            Assert.Equal(value, comment.Created);
            Assert.Equal(DateTimeKind.Unspecified, comment.Created!.Value.Kind);
        }

        [Theory]
        [InlineData("\r\n")]
        [InlineData("\r")]
        public void ClassicCommentTextWithCarriageReturnsMatchesSdkBeforeAndAfterSave(string separator) {
            (byte[] source, _) = CreateClassicCommentMarkupFixture("plain");
            string replacement = "First" + separator + "Second";
            using var expected = EditableFixture(source);
            using (PresentationDocument package = PresentationDocument.Open(expected, true)) {
                ReadSdkComment(package).Text = new P.Text(replacement);
            }

            using var actual = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            PowerPointClassicComment result = Assert.Single(actual.GetClassicComments(actual.Slides[0]));
            result.Text = replacement;
            Assert.Equal(replacement, result.Text);

            using var expectedSaved = PowerPointDocument.Load(new MemoryStream(expected.ToArray(), writable: false));
            using var actualSaved = PowerPointDocument.Load(new MemoryStream(actual.ToBytes(), writable: false));
            Assert.Equal(Assert.Single(expectedSaved.GetClassicComments(expectedSaved.Slides[0])).Text,
                Assert.Single(actualSaved.GetClassicComments(actualSaved.Slides[0])).Text);
        }

        [Theory]
        [InlineData("leading CDATA")]
        [InlineData("trailing CDATA")]
        public void ClassicCommentFieldEditsKeepCDataAndWritePositionBeforeText(string markup) {
            (byte[] source, string part) = CreateClassicCommentMarkupFixture(markup);
            using var presentation = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            PowerPointClassicComment selected = Assert.Single(presentation.GetClassicComments(presentation.Slides[0]));
            if (markup == "leading CDATA") selected.X = global::OfficeIMO.OfficeLength.Points(25);
            else selected.Text = "Revised";
            XElement actual = ReadClassicCommentPart(presentation.ToBytes(), part);
            XNamespace p = actual.Name.Namespace;
            Assert.Equal(new[] { p + "pos", p + "text" }, actual.Elements().Select(child => child.Name));
            Assert.Equal("marker", Assert.Single(actual.Nodes().OfType<XCData>()).Value);
            Assert.Equal(markup == "leading CDATA" ? "200" : "0", (string?)actual.Element(p + "pos")!.Attribute("x"));
            Assert.Equal(markup == "leading CDATA" ? "Before edit" : "Revised", actual.Element(p + "text")!.Value);
        }

        [Fact]
        public void ClassicCommentFieldEditsRejectMalformedExtensionReferences() {
            (byte[] source, _) = CreateClassicCommentMarkupFixture("invalid extension entity");
            using var presentation = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            PowerPointClassicComment comment = Assert.Single(presentation.GetClassicComments(presentation.Slides[0]));
            DateTime? existing = comment.Created;
            Assert.Throws<System.Xml.XmlException>(() => comment.Created = new DateTime(2026, 4, 20, 9, 0, 0, DateTimeKind.Utc));
            Assert.Equal(existing, comment.Created);
        }

        private static (byte[] Bytes, string Part) CreateClassicCommentMarkupFixture(string markup) {
            using var original = PowerPointDocument.Create();
            PowerPointSlide slide = original.AddSlide();
            original.AddClassicComment(slide, new PowerPointCommentAuthor("Reviewer"), "Before edit");
            byte[] source = original.ToBytes();
            using var package = OfficeOpcPackage.Open(new MemoryStream(source, writable: false));
            string main = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string slidePart = package.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
            string partName = package.GetRelatedPartName(slidePart, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments")!;
            if (markup == "plain") return (source, partName);
            XElement comment = ReadClassicCommentPart(source, partName);
            XNamespace p = comment.Name.Namespace;
            switch (markup) {
                case "leading CDATA":
                    comment.Element(p + "pos")!.Remove();
                    comment.AddFirst(new XCData("marker"));
                    break;
                case "trailing CDATA":
                    comment.Add(new XCData("marker"));
                    break;
                case "invalid extension entity":
                    XNamespace extension = "urn:officeimo:test:comment-extension";
                    comment.Add(new XElement(p + "extLst", new XElement(p + "ext", new XAttribute("uri", "{CF2A7480-91B6-4A09-8075-22C63EB620D0}"),
                        new XElement(extension + "payload", "InvalidEntityMarker"))));
                    break;
            }

            string xml = comment.Parent!.ToString(SaveOptions.DisableFormatting);
            if (markup == "invalid extension entity") xml = xml.Replace("InvalidEntityMarker", "&undeclared;");
            byte[] replacement = Encoding.UTF8.GetBytes(xml);
            using var edit = OfficeOpcEditablePackage.Open(new MemoryStream(source, writable: false));
            edit.ReplacePart(partName, replacement, replacement.Length);
            using var output = new MemoryStream();
            edit.Save(output);
            return (output.ToArray(), partName);
        }

        private static XElement ReadClassicCommentPart(byte[] bytes, string partName) {
            using var package = OfficeOpcPackage.Open(new MemoryStream(bytes, writable: false));
            using var part = package.ReadPart(partName);
            using var input = new MemoryStream(part.Array, 0, part.Length, writable: false);
            XElement root = XElement.Load(input);
            return root.Element(root.Name.Namespace + "cm")!;
        }

        [Fact]
        public void AddingClassicCommentsRetainsHeldCommentsAndAuthorIndexesAcrossSaves() {
            using var presentation = PowerPointDocument.Create();
            PowerPointSlide first = presentation.AddSlide();
            PowerPointSlide second = presentation.AddSlide();
            var primary = new PowerPointCommentAuthor("Reviewer", "RV");
            var sameName = new PowerPointCommentAuthor("Reviewer", "R2");
            var when = new DateTime(2026, 4, 20, 9, 0, 0, DateTimeKind.Utc);
            PowerPointClassicComment firstComment = presentation.AddClassicComment(first, primary, "First", created: when);
            PowerPointClassicComment earlierInventory = Assert.Single(presentation.GetClassicComments(first));
            PowerPointClassicComment appended = presentation.AddClassicComment(first, primary, "Second", created: when);
            PowerPointClassicComment acrossSlides = presentation.AddClassicComment(second, primary, "Third", created: when);
            PowerPointClassicComment another = presentation.AddClassicComment(second, sameName, "Other author", created: when);
            Assert.Equal(1U, firstComment.Index);
            Assert.Equal(2U, appended.Index);
            Assert.Equal(3U, acrossSlides.Index);
            Assert.Equal(1U, another.Index);
            Assert.Equal(primary.Initials, acrossSlides.Author.Initials);
            Assert.Equal(sameName.Initials, another.Author.Initials);

            _ = presentation.ToBytes();
            earlierInventory.Text = "First after save";
            appended.Text = "Second after save";
            Assert.Equal("First after save", firstComment.Text);

            using var reopened = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes(), writable: false));
            Assert.Equal(new[] { "First after save", "Second after save" },
                reopened.GetClassicComments(reopened.Slides[0]).Select(item => item.Text));
            Assert.Equal(new[] { 3U, 1U }, reopened.GetClassicComments(reopened.Slides[1]).Select(item => item.Index));
        }

        [Fact]
        public void AddingClassicCommentsIgnoresAuthorAndIndexDecoysInExtensions() {
            const int ns = OfficeXmlNamespaces.PresentationML;
            const int none = OfficeXmlNamespaces.None;
            (byte[] source, string commentPart) = CreateClassicCommentMarkupFixture("plain");
            using var original = OfficeOpcPackage.Open(new MemoryStream(source, writable: false));
            string main = original.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string authorsPart = original.GetRelatedPartName(main, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "commentAuthors")!;
            using var edit = OfficeOpcEditablePackage.Open(new MemoryStream(source, writable: false));
            OfficeXmlTree comments = edit.GetXml(commentPart);
            int lookalike = AddDecoy(comments, "cm");
            comments.SetAttribute(lookalike, none, "authorId", "0");
            comments.SetAttribute(lookalike, none, "idx", "2");
            OfficeXmlTree authors = edit.GetXml(authorsPart);
            lookalike = AddDecoy(authors, "cmAuthor");
            authors.SetAttribute(lookalike, none, "id", "7");
            authors.SetAttribute(lookalike, none, "name", "Another reviewer");
            authors.SetAttribute(lookalike, none, "initials", "AR");
            using var changed = new MemoryStream();
            edit.Save(changed);

            using var presentation = PowerPointDocument.Load(new MemoryStream(changed.ToArray(), writable: false));
            var originalAuthor = new PowerPointCommentAuthor("Reviewer");
            var anotherAuthor = new PowerPointCommentAuthor("Another reviewer", "AR");
            PowerPointSlide slide = presentation.Slides[0];
            PowerPointClassicComment second = presentation.AddClassicComment(slide, originalAuthor, "Second");
            PowerPointClassicComment third = presentation.AddClassicComment(slide, anotherAuthor, "Third");
            Assert.Equal(2U, second.Index);
            Assert.Equal(1U, third.Index);
            Assert.Equal(anotherAuthor.Name, third.Author.Name);
            Assert.Equal(3, presentation.GetClassicComments(slide).Count);

            static int AddDecoy(OfficeXmlTree tree, string name) {
                int extensionList = PowerPointDocument.Append(tree, tree.Root, ns, "extLst");
                int extension = PowerPointDocument.Append(tree, extensionList, ns, "ext");
                tree.SetAttribute(extension, none, "uri", "{605F80EB-C384-4E32-B9F6-A6DDABD38C2A}");
                return PowerPointDocument.Append(tree, extension, ns, name);
            }
        }

        [Theory]
        [InlineData("content type")]
        [InlineData("relationship id")]
        [InlineData("absolute internal target")]
        public void AddingClassicCommentsRejectsMalformedSlideRelationships(string problem) {
            (byte[] original, _) = CreateClassicCommentMarkupFixture("plain");
            using var input = OfficeOpcPackage.Open(new MemoryStream(original, writable: false));
            string main = input.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string slide = input.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
            string relations = OfficeOpcPartNames.GetRelationshipsPartName(slide);
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(original, writable: false));
            if (problem == "content type") {
                package.SetOverride(relations, "application/xml");
            } else {
                OfficeXmlTree tree = package.GetXml(relations);
                int relationship = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship");
                if (problem == "relationship id") {
                    tree.SetAttribute(relationship, OfficeXmlNamespaces.None, "Id", "invalid relationship id");
                } else {
                    tree.SetAttribute(relationship, OfficeXmlNamespaces.None, "Target", "https://example.invalid/layout");
                }
            }
            using var modified = new MemoryStream();
            package.Save(modified);
            byte[] source = modified.ToArray();

            using var presentation = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            PowerPointSlide target = presentation.Slides[0];
            Assert.Throws<InvalidDataException>(() =>
                presentation.AddClassicComment(target, new PowerPointCommentAuthor("Another reviewer"), "New comment"));
        }

        [Fact]
        public void AddingTheFirstClassicCommentKeepsSdkPartNumberingWithAnOrphanCommentPart() {
            const string contentType = "application/vnd.openxmlformats-officedocument.presentationml.comments+xml";
            using var original = PowerPointDocument.Create();
            original.AddSlide();
            using var edit = OfficeOpcEditablePackage.Open(new MemoryStream(original.ToBytes(), writable: false));
            edit.CreateXmlPart("/ppt/comments/archive.xml", contentType, OfficeXmlNamespaces.PresentationML, "cmLst");
            using var modified = new MemoryStream();
            edit.Save(modified);
            byte[] source = modified.ToArray();

            using var presentation = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            presentation.AddClassicComment(presentation.Slides[0], new PowerPointCommentAuthor("Reviewer"), "Added");
            using var result = OfficeOpcPackage.Open(new MemoryStream(presentation.ToBytes(), writable: false));
            Assert.True(result.PartExists("/ppt/comments/archive.xml"));
            string main = result.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string slide = result.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
            Assert.Equal("/ppt/comments/comment1.xml", result.GetRelatedPartName(slide, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments"));
        }

        [Fact]
        public void AddingClassicCommentsTypesNewRelationshipsEvenWithAnUnusualDefault() {
            using var original = PowerPointDocument.Create();
            original.AddSlide();
            byte[] source = original.ToBytes();
            using var input = OfficeOpcPackage.Open(new MemoryStream(source, writable: false));
            string main = input.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string slide = input.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
            string slideRelationships = OfficeOpcPartNames.GetRelationshipsPartName(slide);
            using var edit = OfficeOpcEditablePackage.Open(new MemoryStream(source, writable: false));
            edit.DeletePart(slideRelationships);
            foreach (string part in edit.PartNames.Where(name => name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))) {
                edit.SetOverride(part, OfficeOpcEditablePackage.RelationshipContentType);
            }
            OfficeXmlTree types = edit.ContentTypes;
            const int ns = OfficeXmlNamespaces.ContentTypes;
            int defaults = types.FindChild(types.Root, ns, "Default");
            while (defaults != OfficeXmlTree.NoNode && types.GetAttribute(defaults, OfficeXmlNamespaces.None, "Extension") != "rels") {
                defaults = types.FindNextSibling(defaults, ns, "Default");
            }
            Assert.NotEqual(OfficeXmlTree.NoNode, defaults);
            types.SetAttribute(defaults, OfficeXmlNamespaces.None, "ContentType", "application/xml");
            using var changed = new MemoryStream();
            edit.Save(changed);

            using var presentation = PowerPointDocument.Load(new MemoryStream(changed.ToArray(), writable: false));
            presentation.AddClassicComment(presentation.Slides[0], new PowerPointCommentAuthor("Reviewer"), "First review");
            byte[] saved = presentation.ToBytes();
            using var result = OfficeOpcPackage.Open(new MemoryStream(saved, writable: false));
            Assert.Equal(OfficeOpcEditablePackage.RelationshipContentType, result.GetContentType(slideRelationships));

            using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
            Assert.Equal("First review", Assert.Single(reopened.GetClassicComments(reopened.Slides[0])).Text);
        }

        [Fact]
        public void AddingClassicCommentsWrapsPersistedAuthorIndexAndKeepsTheHighestUsedIndex() {
            const int ns = OfficeXmlNamespaces.PresentationML;
            const string type = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "commentAuthors";
            (byte[] original, _) = CreateClassicCommentMarkupFixture("plain");
            using var input = OfficeOpcPackage.Open(new MemoryStream(original, writable: false));
            string main = input.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string part = input.GetRelatedPartName(main, type)!;
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(original, writable: false));
            OfficeXmlTree authors = package.GetXml(part);
            int author = authors.FindChild(authors.Root, ns, "cmAuthor");
            authors.SetAttribute(author, OfficeXmlNamespaces.None, "lastIdx", "4294967295");
            using var modified = new MemoryStream();
            package.Save(modified);

            using var actual = PowerPointDocument.Load(new MemoryStream(modified.ToArray(), writable: false));
            PowerPointSlide slide = actual.Slides[0];
            var reviewer = new PowerPointCommentAuthor("Reviewer");
            Assert.Equal(0U, actual.AddClassicComment(slide, reviewer, "Wrap to zero").Index);
            Assert.Equal(2U, actual.AddClassicComment(slide, reviewer, "Continue after the highest").Index);
            using var saved = OfficeOpcPackage.Open(new MemoryStream(actual.ToBytes(), writable: false));
            using var read = saved.ReadPart(part);
            using var stream = new MemoryStream(read.Array, 0, read.Length, writable: false);
            XElement root = XElement.Load(stream);
            Assert.Equal("2", (string?)root.Element(root.Name.Namespace + "cmAuthor")!.Attribute("lastIdx"));
        }

        [Fact]
        public void RemovingClassicCommentsReconcilesAuthorsAcrossSlidesAndIgnoresExtensionDecoys() {
            const int ns = OfficeXmlNamespaces.PresentationML;
            const string commentType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments";
            const string authorType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "commentAuthors";
            using var original = PowerPointDocument.Create();
            PowerPointSlide first = original.AddSlide();
            PowerPointSlide second = original.AddSlide();
            var reviewer = new PowerPointCommentAuthor("Reviewer", "R");
            original.AddClassicComment(first, reviewer, "Earlier");
            original.AddClassicComment(first, new PowerPointCommentAuthor("Editor", "E"), "Other author");
            original.AddClassicComment(second, reviewer, "Later");

            byte[] bytes = original.ToBytes();
            using var originalPackage = OfficeOpcPackage.Open(new MemoryStream(bytes, writable: false));
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(bytes, writable: false));
            string main = originalPackage.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string[] slides = originalPackage.GetRelationships(main).Where(edge => edge.Type == OfficeOpcPackage.SlideRelationshipType)
                .Select(edge => edge.TargetPartName!).ToArray();
            string firstComments = originalPackage.GetRelatedPartName(slides[0], commentType)!;
            string secondComments = originalPackage.GetRelatedPartName(slides[1], commentType)!;
            string authors = originalPackage.GetRelatedPartName(main, authorType)!;

            OfficeXmlTree commentTree = package.GetXml(firstComments);
            int decoy = AddDecoy(commentTree, "cm");
            commentTree.SetAttribute(decoy, OfficeXmlNamespaces.None, "authorId", "0");
            commentTree.SetAttribute(decoy, OfficeXmlNamespaces.None, "idx", "999");
            OfficeXmlTree authorTree = package.GetXml(authors);
            decoy = AddDecoy(authorTree, "cmAuthor");
            authorTree.SetAttribute(decoy, OfficeXmlNamespaces.None, "id", "0");
            authorTree.SetAttribute(decoy, OfficeXmlNamespaces.None, "name", "Extension author");
            using var source = new MemoryStream();
            package.Save(source);

            using var actual = PowerPointDocument.Load(new MemoryStream(source.ToArray(), writable: false));
            PowerPointClassicComment later = Assert.Single(actual.GetClassicComments(actual.Slides[1]));
            later.Remove();
            Assert.Throws<InvalidOperationException>(() => later.Remove());
            Assert.Throws<InvalidOperationException>(() => later.Text);
            Assert.Empty(actual.GetClassicComments(actual.Slides[1]));
            IReadOnlyList<PowerPointClassicComment> kept = actual.GetClassicComments(actual.Slides[0]);
            using (var saved = OfficeOpcEditablePackage.Open(new MemoryStream(actual.ToBytes(), writable: false))) {
                Assert.False(saved.PartExists(secondComments));
                OfficeXmlTree root = saved.GetXml(authors);
                int entry = root.FindChild(root.Root, ns, "cmAuthor");
                Assert.Equal("1", root.GetAttribute(entry, OfficeXmlNamespaces.None, "lastIdx"));
            }

            kept[0].Remove();
            Assert.Equal("Other author", kept[1].Text);
            using (var saved = OfficeOpcEditablePackage.Open(new MemoryStream(actual.ToBytes(), writable: false))) {
                OfficeXmlTree root = saved.GetXml(authors);
                int remaining = root.FindChild(root.Root, ns, "cmAuthor");
                Assert.Equal("Editor", root.GetAttribute(remaining, OfficeXmlNamespaces.None, "name"));
                Assert.Equal(OfficeXmlTree.NoNode, root.FindNextSibling(remaining, ns, "cmAuthor"));
                Assert.NotEqual(OfficeXmlTree.NoNode, root.FindChild(root.Root, ns, "extLst"));
                OfficeXmlTree comments = saved.GetXml(firstComments);
                Assert.NotEqual(OfficeXmlTree.NoNode, comments.FindChild(comments.Root, ns, "extLst"));
            }

            kept[1].Remove();
            using var finished = OfficeOpcEditablePackage.Open(new MemoryStream(actual.ToBytes(), writable: false));
            Assert.False(finished.PartExists(firstComments));
            Assert.False(finished.PartExists(authors));

            static int AddDecoy(OfficeXmlTree tree, string name) {
                int extensions = PowerPointDocument.Append(tree, tree.Root, ns, "extLst");
                int extension = PowerPointDocument.Append(tree, extensions, ns, "ext");
                tree.SetAttribute(extension, OfficeXmlNamespaces.None, "uri", "{72335406-67F9-4AE8-83E7-3FEBB41B7A5C}");
                return PowerPointDocument.Append(tree, extension, ns, name);
            }
        }

        [Fact]
        public void RemovingClassicCommentsKeepsHeldSurvivorAcrossSaves() {
            using var original = PowerPointDocument.Create();
            PowerPointSlide initial = original.AddSlide();
            var reviewer = new PowerPointCommentAuthor("Reviewer", "R");
            original.AddClassicComment(initial, reviewer, "Removed");
            original.AddClassicComment(initial, reviewer, "Survivor");

            using var actual = PowerPointDocument.Load(new MemoryStream(original.ToBytes(), writable: false));
            IReadOnlyList<PowerPointClassicComment> held = actual.GetClassicComments(actual.Slides[0]);
            held[0].Remove();

            _ = actual.ToBytes();
            Assert.Throws<InvalidOperationException>(() => held[0].Index);
            held[1].Text = "Survivor changed";
            Assert.Equal("Survivor changed", Assert.Single(actual.GetClassicComments(actual.Slides[0])).Text);
        }

        [Fact]
        public void AddingAClassicCommentAfterRemovingTheLastOneStaysOnThePackagePath() {
            using var original = PowerPointDocument.Create();
            PowerPointSlide first = original.AddSlide();
            original.AddClassicComment(first, new PowerPointCommentAuthor("First reviewer"), "First comment");
            using var presentation = PowerPointDocument.Load(new MemoryStream(original.ToBytes(), writable: false));
            PowerPointSlide slide = Assert.Single(presentation.Slides);

            Assert.Single(presentation.GetClassicComments(slide)).Remove();
            PowerPointClassicComment added = presentation.AddClassicComment(slide,
                new PowerPointCommentAuthor("Second reviewer"), "Second comment");

            Assert.Equal("Second comment", added.Text);
            using var saved = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes(), writable: false));
            PowerPointClassicComment reopened = Assert.Single(saved.GetClassicComments(Assert.Single(saved.Slides)));
            Assert.Equal("Second comment", reopened.Text);
            Assert.Equal("Second reviewer", reopened.Author.Name);
        }

        [Fact]
        public void RemovingTheLastClassicCommentDoesNotDeleteAPartThatAnotherSlideOwns() {
            const string commentType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments";
            using var original = PowerPointDocument.Create();
            PowerPointSlide first = original.AddSlide();
            original.AddSlide();
            original.AddClassicComment(first, new PowerPointCommentAuthor("Reviewer"), "Shared");
            byte[] bytes = original.ToBytes();

            using var input = OfficeOpcPackage.Open(new MemoryStream(bytes, writable: false));
            string main = input.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string[] slides = input.GetRelationships(main).Where(edge => edge.Type == OfficeOpcPackage.SlideRelationshipType)
                .Select(edge => edge.TargetPartName!).ToArray();
            string comments = input.GetRelatedPartName(slides[0], commentType)!;
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(bytes, writable: false));
            package.AddRelationship(slides[1], commentType, comments, id: "rIdSharedClassicComments");

            using var shared = new MemoryStream();
            package.Save(shared);
            using var actual = PowerPointDocument.Load(new MemoryStream(shared.ToArray(), writable: false));
            Assert.Single(actual.GetClassicComments(actual.Slides[1]));
            Assert.Single(actual.GetClassicComments(actual.Slides[0])).Remove();

            using var saved = OfficeOpcPackage.Open(new MemoryStream(actual.ToBytes(), writable: false));
            Assert.Null(saved.GetRelatedPartName(slides[0], commentType));
            Assert.Equal(comments, saved.GetRelatedPartName(slides[1], commentType));
            Assert.Empty(actual.GetClassicComments(actual.Slides[1]));
        }

        [Theory]
        [InlineData("missing target")]
        [InlineData("missing media")]
        [InlineData("wrong fixed type")]
        [InlineData("wrong modern type")]
        [InlineData("reserved relationship prefix")]
        [InlineData("reserved catalog prefix")]
        public void RemovingClassicCommentsRejectsMalformedPackageMetadata(string problem) {
            using var original = PowerPointDocument.Create();
            PowerPointSlide slide = original.AddSlide();
            var reviewer = new PowerPointCommentAuthor("Reviewer");
            original.AddClassicComment(slide, reviewer, "First");
            original.AddClassicComment(slide, reviewer, "Second");
            string? modernPart = null;
            if (problem == "wrong modern type") {
                original.AddModernComment(slide, reviewer, "Modern");
                modernPart = PowerPointPackageFixture.ModernComments(slide).Name;
            }
            byte[] bytes = original.ToBytes();

            using var input = OfficeOpcPackage.Open(new MemoryStream(bytes, writable: false));
            string main = input.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string slidePart = input.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(bytes, writable: false));
            if (problem == "missing target") {
                package.AddRelationship(slidePart, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image",
                    "../media/missing.png", id: "rIdMissingImage");
            } else if (problem == "missing media") {
                package.AddDefaultContentType("mp4", "video/mp4");
                package.AddRelationship(slidePart, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "video",
                    "../media/missing.mp4", id: "rIdMissingVideo");
            } else if (problem == "wrong fixed type") {
                string propertiesType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "presProps";
                string? propertiesPart = input.GetRelatedPartName(main, propertiesType);
                if (propertiesPart == null) {
                    propertiesPart = "/ppt/presProps.xml";
                    package.CreateXmlPart(propertiesPart, "application/xml", OfficeXmlNamespaces.PresentationML, "presentationPr");
                    package.AddRelationship(main, propertiesType, propertiesPart, id: "rIdWrongProperties");
                } else {
                    package.SetOverride(propertiesPart, "application/xml");
                }
            } else if (modernPart != null) {
                package.SetOverride(modernPart, "application/xml");
            } else {
                bool catalog = problem == "reserved catalog prefix";
                string part = catalog ? OfficeOpcEditablePackage.ContentTypesPartName : OfficeOpcPartNames.GetRelationshipsPartName(slidePart);
                string root = catalog ? "<Types" : "<Relationships";
                string xml = Encoding.UTF8.GetString(package.ReadPartBytes(part));
                Assert.Contains(root, xml);
                byte[] malformed = Encoding.UTF8.GetBytes(xml.Replace(root, root + " xmlns:xml=\"urn:wrong\""));
                package.ReplacePart(part, malformed, malformed.Length);
            }

            using var modified = new MemoryStream();
            package.Save(modified);
            byte[] source = modified.ToArray();
            using var actual = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            PowerPointClassicComment comment = actual.GetClassicComments(actual.Slides[0])[0];
            Assert.Throws<InvalidDataException>(comment.Remove);
            Assert.Equal("First", comment.Text);
        }

        [Theory]
        [InlineData("changed relationship")]
        [InlineData("new relationship part")]
        [InlineData("replaced relationship part")]
        [InlineData("changed content type")]
        public void RemovingClassicCommentsRevalidatesPackageGraphAfterAnInterveningEdit(string change) {
            using var original = PowerPointDocument.Create();
            PowerPointSlide slide = original.AddSlide();
            var reviewer = new PowerPointCommentAuthor("Reviewer");
            original.AddClassicComment(slide, reviewer, "First");
            original.AddClassicComment(slide, reviewer, "Second");
            original.AddClassicComment(slide, reviewer, "Third");
            byte[] bytes = original.ToBytes();

            using var input = OfficeOpcPackage.Open(new MemoryStream(bytes, writable: false));
            string main = input.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string slidePart = input.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
            using var actual = PowerPointDocument.Load(new MemoryStream(bytes, writable: false));
            IReadOnlyList<PowerPointClassicComment> comments = actual.GetClassicComments(actual.Slides[0]);
            comments[0].Remove();

            OfficeOpcEditablePackage package = actual.EditablePackage!;
            if (change == "changed content type") {
                package.SetOverride(slidePart, "application/xml");
            } else if (change == "replaced relationship part") {
                string part = OfficeOpcPartNames.GetRelationshipsPartName(slidePart);
                string xml = Encoding.UTF8.GetString(package.ReadPartBytes(part));
                Assert.Contains("<Relationships", xml);
                byte[] malformed = Encoding.UTF8.GetBytes(xml.Replace("<Relationships", "<Relationships xmlns:xml=\"urn:wrong\""));
                package.ReplacePart(part, malformed, malformed.Length);
            } else {
                string owner = change == "new relationship part"
                    ? input.GetRelatedPartName(null, OfficeOpcPackage.CorePropertiesRelationshipType)!
                    : slidePart;
                Assert.Equal(change == "changed relationship", package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(owner)));
                package.AddRelationship(owner, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image",
                    "/ppt/media/missing.png", id: "rIdMissingImage");
            }
            actual.MarkPackageEdited();

            Assert.Throws<InvalidDataException>(comments[1].Remove);
            Assert.Equal("Second", comments[1].Text);
        }

        [Fact]
        public void RemovingClassicCommentsRefusesAnUnsafeEditWhenTheRelationshipPartIsAlsoReferenced() {
            const int ns = OfficeXmlNamespaces.PackageRelationships;
            const string prefix = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
            using var original = PowerPointDocument.Create();
            PowerPointSlide first = original.AddSlide();
            PowerPointSlide second = original.AddSlide();
            var reviewer = new PowerPointCommentAuthor("Reviewer");
            original.AddClassicComment(first, reviewer, "First");
            original.AddClassicComment(second, reviewer, "Second");
            byte[] bytes = original.ToBytes();

            using var input = OfficeOpcPackage.Open(new MemoryStream(bytes, writable: false));
            string main = input.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string[] slides = input.GetRelationships(main).Where(edge => edge.Type == OfficeOpcPackage.SlideRelationshipType)
                .Select(edge => edge.TargetPartName!).ToArray();
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(bytes, writable: false));
            OfficeXmlTree relationships = package.GetRelationships(slides[0]);
            for (int edge = relationships.FindChild(relationships.Root, ns, "Relationship"); edge != OfficeXmlTree.NoNode;) {
                int next = relationships.FindNextSibling(edge, ns, "Relationship");
                if (relationships.GetAttribute(edge, OfficeXmlNamespaces.None, "Type") != prefix + "comments") relationships.Remove(edge);
                edge = next;
            }
            package.AddRelationship(slides[1], prefix + "package", OfficeOpcPartNames.GetRelationshipsPartName(slides[0]), id: "rIdAliasedRelationships");
            using var changed = new MemoryStream();
            package.Save(changed);
            byte[] source = changed.ToArray();

            using var actual = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            PowerPointClassicComment comment = Assert.Single(actual.GetClassicComments(actual.Slides[0]));
            Assert.Throws<InvalidDataException>(comment.Remove);
            Assert.Equal("First", comment.Text);
        }

        [Fact]
        public void ReassigningClassicCommentReconcilesBothAuthorsAndIgnoresExtensionDecoys() {
            const int ns = OfficeXmlNamespaces.PresentationML;
            const string commentType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments";
            const string authorType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "commentAuthors";
            using var original = PowerPointDocument.Create();
            PowerPointSlide first = original.AddSlide();
            PowerPointSlide second = original.AddSlide();
            var alice = new PowerPointCommentAuthor("Alice", "A");
            var bob = new PowerPointCommentAuthor("Bob", "B");
            original.AddClassicComment(first, alice, "Earlier Alice");
            original.AddClassicComment(first, bob, "Earlier Bob");
            original.AddClassicComment(second, alice, "Reassign me");

            byte[] bytes = original.ToBytes();
            using var input = OfficeOpcPackage.Open(new MemoryStream(bytes, writable: false));
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(bytes, writable: false));
            string main = input.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string slide = input.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
            string comments = input.GetRelatedPartName(slide, commentType)!;
            string authors = input.GetRelatedPartName(main, authorType)!;
            OfficeXmlTree commentTree = package.GetXml(comments);
            int extensionList = PowerPointDocument.Append(commentTree, commentTree.Root, ns, "extLst");
            int extension = PowerPointDocument.Append(commentTree, extensionList, ns, "ext");
            commentTree.SetAttribute(extension, OfficeXmlNamespaces.None, "uri", "{D1527B36-157C-4F24-A551-DC8198B5AF6D}");
            int decoy = PowerPointDocument.Append(commentTree, extension, ns, "cm");
            commentTree.SetAttribute(decoy, OfficeXmlNamespaces.None, "authorId", "1");
            commentTree.SetAttribute(decoy, OfficeXmlNamespaces.None, "idx", "999");
            using var source = new MemoryStream();
            package.Save(source);

            using var actual = PowerPointDocument.Load(new MemoryStream(source.ToArray(), writable: false));
            PowerPointClassicComment held = Assert.Single(actual.GetClassicComments(actual.Slides[1]));
            held.SetAuthor(bob);
            held.SetAuthor(bob);
            Assert.Equal("Bob", held.Author.Name);
            Assert.Equal(2U, held.Index);
            Assert.Equal("Reassign me", held.Text);
            using var saved = OfficeOpcEditablePackage.Open(new MemoryStream(actual.ToBytes(), writable: false));

            OfficeXmlTree authorTree = saved.GetXml(authors);
            int firstAuthor = authorTree.FindChild(authorTree.Root, ns, "cmAuthor");
            int secondAuthor = authorTree.FindNextSibling(firstAuthor, ns, "cmAuthor");
            Assert.Equal("Alice", authorTree.GetAttribute(firstAuthor, OfficeXmlNamespaces.None, "name"));
            Assert.Equal("1", authorTree.GetAttribute(firstAuthor, OfficeXmlNamespaces.None, "lastIdx"));
            Assert.Equal("Bob", authorTree.GetAttribute(secondAuthor, OfficeXmlNamespaces.None, "name"));
            Assert.Equal("2", authorTree.GetAttribute(secondAuthor, OfficeXmlNamespaces.None, "lastIdx"));
            OfficeXmlTree savedComments = saved.GetXml(comments);
            Assert.NotEqual(OfficeXmlTree.NoNode, savedComments.FindChild(savedComments.Root, ns, "extLst"));

            Assert.Equal("Bob", held.Author.Name);
            held.Text = "Changed after save";
            Assert.Equal("Changed after save", Assert.Single(actual.GetClassicComments(actual.Slides[1])).Text);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ReassigningClassicCommentCreatesNewAuthorAndPrunesUnusedAuthor(bool declareStrictAlias) {
            using var original = PowerPointDocument.Create();
            original.AddClassicComment(original.AddSlide(), new PowerPointCommentAuthor("Original", "O"), "Preserved text");

            byte[] source = original.ToBytes();
            if (declareStrictAlias) {
                using var input = OfficeOpcPackage.Open(new MemoryStream(source, writable: false));
                string main = input.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
                string authorPart = input.GetRelatedPartName(main, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "commentAuthors")!;
                using var package = OfficeOpcEditablePackage.Open(new MemoryStream(source, writable: false));
                OfficeXmlTree authors = package.GetXml(authorPart);
                authors.DeclareNamespace(authors.Root, "strict", "http://purl.oclc.org/ooxml/presentationml/main");
                using var changed = new MemoryStream();
                package.Save(changed);
                source = changed.ToArray();
            }

            using var actual = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            PowerPointClassicComment held = Assert.Single(actual.GetClassicComments(actual.Slides[0]));
            held.SetAuthor(new PowerPointCommentAuthor("New", "N"));
            byte[] saved = actual.ToBytes();
            Assert.Equal("New", held.Author.Name);
            Assert.Equal("N", held.Author.Initials);
            Assert.Equal(1U, held.Index);
            Assert.Equal("Preserved text", held.Text);

            using var stream = new MemoryStream(saved, writable: false);
            using PresentationDocument reopened = PresentationDocument.Open(stream, isEditable: false);
            P.CommentAuthor author = Assert.Single(reopened.PresentationPart!.CommentAuthorsPart!.CommentAuthorList!.Elements<P.CommentAuthor>());
            Assert.Equal("New", author.Name!.Value);
            Assert.Equal(1U, author.Id!.Value);
            Assert.Equal(1U, author.ColorIndex!.Value);
            Assert.Equal(1U, author.LastIndex!.Value);
            using var owned = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
            Assert.Equal("New", Assert.Single(owned.GetClassicComments(owned.Slides[0])).Author.Name);
        }

        [Fact]
        public void ReassigningClassicCommentToItsPreviouslyUnlistedAuthorKeepsItsIndex() {
            using var original = PowerPointDocument.Create();
            original.AddClassicComment(original.AddSlide(), new PowerPointCommentAuthor("Original"), "Stored comment");
            using var actual = PowerPointPackageFixture.LoadEdited(original, package => {
                PresentationPart main = package.PresentationPart!;
                main.DeletePart(main.CommentAuthorsPart!);
            });
            PowerPointClassicComment held = Assert.Single(actual.GetClassicComments(actual.Slides[0]));
            held.SetAuthor(new PowerPointCommentAuthor("Replacement"));
            Assert.Equal("Replacement", held.Author.Name);
            Assert.Equal(1U, held.Index);
            Assert.Equal(0U, GetClassicAuthor(actual, "Replacement").LastIndex!.Value);
        }

        [Fact]
        public void ClassicComments_CreateEditReassignRemove_AndRoundTripPpt() {
            byte[] binary;
            using (PowerPointDocument presentation = PowerPointDocument.Create()) {
                PowerPointSlide slide = presentation.AddSlide();
                var alice = new PowerPointCommentAuthor("Alice Reviewer", "AR");
                var bob = new PowerPointCommentAuthor("Bob Reviewer", "BR");
                PowerPointClassicComment first = presentation.AddClassicComment(slide,
                    alice, "First review", global::OfficeIMO.OfficeLength.Points(120 / 8D), global::OfficeIMO.OfficeLength.Points(240 / 8D),
                    new DateTime(2026, 8, 1, 9, 0, 0, DateTimeKind.Utc));
                PowerPointClassicComment removed = presentation.AddClassicComment(slide,
                    alice, "Remove me");

                first.Text = "Updated review";
                first.X = global::OfficeIMO.OfficeLength.Points(-25 / 8D);
                first.Y = global::OfficeIMO.OfficeLength.Points(900 / 8D);
                first.SetAuthor(bob);
                removed.Remove();

                PowerPointClassicComment current = Assert.Single(
                    presentation.GetClassicComments(slide));
                Assert.Equal("Bob Reviewer", current.Author.Name);
                Assert.Equal("Updated review", current.Text);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(-25 / 8D), current.X);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(900 / 8D), current.Y);
                var preflight = presentation.AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite, string.Join(Environment.NewLine,
                    preflight.Findings.Select(finding => finding.Code + ": " + finding.Description)));
                binary = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            using PowerPointDocument roundTrip = PowerPointDocument.Load(
                new MemoryStream(binary, writable: false));
            PowerPointReviewComment projected = Assert.Single(
                roundTrip.InspectReviewComments().Comments);
            Assert.Equal(PowerPointCommentKind.Classic, projected.Kind);
            Assert.Equal("Bob Reviewer", projected.AuthorName);
            Assert.Equal("Updated review", projected.Text);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(-25 / 8D), projected.X);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(900 / 8D), projected.Y);
        }

        [Fact]
        public void ClassicCommentMutation_RecomputesRetainedAuthorLastIndex() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            var alice = new PowerPointCommentAuthor("Alice", "A");
            var bob = new PowerPointCommentAuthor("Bob", "B");
            presentation.AddClassicComment(slide, alice, "First");
            PowerPointClassicComment second = presentation.AddClassicComment(
                slide, alice, "Second");
            PowerPointClassicComment third = presentation.AddClassicComment(
                slide, alice, "Third");

            third.SetAuthor(bob);
            Assert.Equal(2U, GetClassicAuthor(presentation, "Alice").LastIndex!.Value);

            second.Remove();
            Assert.Equal(1U, GetClassicAuthor(presentation, "Alice").LastIndex!.Value);
            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            Assert.NotEmpty(presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ClassicCommentMutation_RejectsMissingTimestamp() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointClassicComment comment = presentation.AddClassicComment(
                presentation.AddSlide(),
                new PowerPointCommentAuthor("Reviewer", "R"), "Review");
            DateTime? created = comment.Created;

            Assert.Throws<ArgumentNullException>(() => comment.Created = null);

            Assert.Equal(created, comment.Created);
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void RemovingSlideWithClassicCommentsReconcilesAuthorsAndIgnoresExtensionDecoys() {
            const int ns = OfficeXmlNamespaces.PresentationML;
            const string prefix = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
            using var original = PowerPointDocument.Create();
            PowerPointSlide first = original.AddSlide();
            PowerPointSlide second = original.AddSlide();
            original.AddSlide();
            var reviewer = new PowerPointCommentAuthor("Reviewer");
            original.AddClassicComment(first, reviewer, "Earlier");
            original.AddClassicComment(second, reviewer, "Later");
            original.AddClassicComment(second, new PowerPointCommentAuthor("Departing"), "Only on second slide");

            byte[] source = original.ToBytes();
            using var input = OfficeOpcPackage.Open(new MemoryStream(source, writable: false));
            string main = input.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string[] slides = input.GetRelationships(main).Where(edge => edge.Type == OfficeOpcPackage.SlideRelationshipType)
                .Select(edge => edge.TargetPartName!).ToArray();
            string keptComments = input.GetRelatedPartName(slides[0], prefix + "comments")!;
            string removedComments = input.GetRelatedPartName(slides[1], prefix + "comments")!;
            string authorPart = input.GetRelatedPartName(main, prefix + "commentAuthors")!;
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(source, writable: false));
            OfficeXmlTree comments = package.GetXml(keptComments);
            int extensions = PowerPointDocument.Append(comments, comments.Root, ns, "extLst");
            int extension = PowerPointDocument.Append(comments, extensions, ns, "ext");
            comments.SetAttribute(extension, OfficeXmlNamespaces.None, "uri", "{7619916C-B54F-4B96-819D-EE7601FD81B5}");
            int decoy = PowerPointDocument.Append(comments, extension, ns, "cm");
            comments.SetAttribute(decoy, OfficeXmlNamespaces.None, "authorId", "0");
            comments.SetAttribute(decoy, OfficeXmlNamespaces.None, "idx", "999");
            using var changed = new MemoryStream();
            package.Save(changed);

            using var actual = PowerPointDocument.Load(new MemoryStream(changed.ToArray(), writable: false));
            PowerPointClassicComment held = Assert.Single(actual.GetClassicComments(actual.Slides[0]));
            PowerPointClassicComment leaving = actual.GetClassicComments(actual.Slides[1])[0];
            actual.RemoveSlide(1);
            Assert.Throws<InvalidOperationException>(() => leaving.Index);
            Assert.Equal("Earlier", held.Text);
            Assert.Equal(2, actual.Slides.Count);

            using var saved = OfficeOpcEditablePackage.Open(new MemoryStream(actual.ToBytes(), writable: false));
            Assert.False(saved.PartExists(removedComments));
            OfficeXmlTree authors = saved.GetXml(authorPart);
            int retained = authors.FindChild(authors.Root, ns, "cmAuthor");
            Assert.Equal("Reviewer", authors.GetAttribute(retained, OfficeXmlNamespaces.None, "name"));
            Assert.Equal("1", authors.GetAttribute(retained, OfficeXmlNamespaces.None, "lastIdx"));
            Assert.Equal(OfficeXmlTree.NoNode, authors.FindNextSibling(retained, ns, "cmAuthor"));
            OfficeXmlTree survivingComments = saved.GetXml(keptComments);
            Assert.NotEqual(OfficeXmlTree.NoNode, survivingComments.FindChild(survivingComments.Root, ns, "extLst"));
        }

        [Fact]
        public void RemovingTheOnlyClassicallyCommentedSlideRemovesItsAuthorPart() {
            using var original = PowerPointDocument.Create();
            original.AddSlide();
            original.AddClassicComment(original.AddSlide(), new PowerPointCommentAuthor("Reviewer"), "Only review");
            byte[] bytes = original.ToBytes();
            using var input = OfficeOpcPackage.Open(new MemoryStream(bytes, writable: false));
            string main = input.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string authors = input.GetRelatedPartName(main, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "commentAuthors")!;
            using var actual = PowerPointDocument.Load(new MemoryStream(bytes, writable: false));
            actual.RemoveSlide(1);
            Assert.Single(actual.Slides);

            using var saved = OfficeOpcEditablePackage.Open(new MemoryStream(actual.ToBytes(), writable: false));
            Assert.False(saved.PartExists(authors));
        }

        [Theory]
        [InlineData(true, false)]
        [InlineData(false, true)]
        [InlineData(true, true)]
        public void RemovingCommentedSlidesSupportsStrictAndPreservesVendorParts(bool strict, bool vendorPart) {
            const string vendorName = "/ppt/vendor/surviving.xml";
            const string vendorRelationship = "urn:officeimo:test:surviving-part";
            byte[] vendorPayload = Encoding.UTF8.GetBytes("<data xmlns='urn:officeimo:test:surviving-part'/>");
            using var original = PowerPointDocument.Create();
            PowerPointSlide departing = original.AddSlide();
            PowerPointSlide surviving = original.AddSlide();
            var reviewer = new PowerPointCommentAuthor("Reviewer");
            original.AddClassicComment(surviving, reviewer, "Keep this comment");
            original.AddClassicComment(departing, reviewer, "Remove this comment");
            if (vendorPart) {
                var editable = original.EditablePackage!;
                editable.CreateBinaryPart(vendorName, "application/vnd.officeimo.test+xml", vendorPayload);
                editable.AddRelationship(surviving.PartRef.Name, vendorRelationship, vendorName);
            }
            byte[] source = original.ToBytes();
            if (strict) source = PowerPointUnchangedSaveTests.CreateStrictDeck(source);
            using var presentation = PowerPointDocument.Load(new MemoryStream(source, writable: false));

            presentation.RemoveSlide(0);

            byte[] saved = presentation.ToBytes();
            using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
            PowerPointSlide remaining = Assert.Single(reopened.Slides);
            var comment = Assert.Single(reopened.GetClassicComments(remaining));
            Assert.Equal("Keep this comment", comment.Text);
            Assert.Equal(comment.Index, GetClassicAuthor(reopened, "Reviewer").LastIndex!.Value);
            if (vendorPart) {
                using var package = OfficeOpcEditablePackage.Open(new MemoryStream(saved, writable: false));
                Assert.Equal(vendorPayload, package.ReadPartBytes(vendorName));
                Assert.Contains(remaining.PartRef.InternalRelationships(vendorRelationship),
                    edge => edge.TargetPart.Name == vendorName);
            }
        }

        [Theory]
        [InlineData("escaped shared image owner")]
        [InlineData("escaped removed slide")]
        [InlineData("mixed slide list namespace")]
        [InlineData("uncommented strict slide before a commented transitional slide")]
        [InlineData("dual slide relationship namespaces")]
        [InlineData("malformed surviving slide")]
        [InlineData("wrong root on surviving slide")]
        public void RemovingACommentedSlideValidatesUnusualSlideInventoriesBeforeEditing(string problem) {
            const int p = OfficeXmlNamespaces.PresentationML;
            const int relationships = OfficeXmlNamespaces.PackageRelationships;
            const int none = OfficeXmlNamespaces.None;
            const string presentationNamespace = "http://schemas.openxmlformats.org/presentationml/2006/main";
            const string photo = "/ppt/media/shared-review.png";
            const string aliased = "/ppt/slides/slide%2520alias.xml";
            using var original = PowerPointDocument.Create();
            PowerPointSlide first = original.AddSlide();
            PowerPointSlide second = original.AddSlide();
            bool mixedNamespace = problem is "mixed slide list namespace" or "uncommented strict slide before a commented transitional slide";
            if (problem != "uncommented strict slide before a commented transitional slide") {
                original.AddClassicComment(first, new PowerPointCommentAuthor("First"), "First review");
            }
            if (mixedNamespace) {
                original.AddClassicComment(second, new PowerPointCommentAuthor("Second"), "Second review");
            }
            byte[] bytes = original.ToBytes();
            using var input = OfficeOpcPackage.Open(new MemoryStream(bytes, writable: false));
            string main = input.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            OfficeOpcRelationship[] links = input.GetRelationships(main).Where(edge => edge.Type == OfficeOpcPackage.SlideRelationshipType).ToArray();
            string firstPart = links[0].TargetPartName!;
            string secondPart = links[1].TargetPartName!;
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(bytes, writable: false));

            if (mixedNamespace) {
                OfficeXmlTree presentation = package.GetXml(main);
                int list = presentation.FindChild(presentation.Root, p, "sldIdLst");
                int entry = presentation.FindChild(list, p, "sldId");
                int strict = presentation.CreateElement("http://purl.oclc.org/ooxml/presentationml/main", "sldId", "strict");
                presentation.SetAttribute(strict, none, "id", presentation.GetAttribute(entry, none, "id"));
                presentation.SetAttribute(strict, OfficeXmlNamespaces.Relationships, "id", links[0].Id);
                presentation.InsertBefore(list, strict, entry);
                presentation.Remove(entry);
            } else if (problem == "dual slide relationship namespaces") {
                using var stream = new MemoryStream(package.ReadPartBytes(main), writable: false);
                XElement presentation = XElement.Load(stream);
                XNamespace pml = presentationNamespace;
                XNamespace strict = "http://purl.oclc.org/ooxml/officeDocument/relationships";
                XElement entry = presentation.Element(pml + "sldIdLst")!.Elements(pml + "sldId").First();
                entry.Add(new XAttribute(XNamespace.Xmlns + "strict", strict.NamespaceName));
                entry.Add(new XAttribute(strict + "id", links[1].Id));
                byte[] changedXml = Encoding.UTF8.GetBytes(presentation.ToString(SaveOptions.DisableFormatting));
                package.ReplacePart(main, changedXml, changedXml.Length);
            } else if (problem is "malformed surviving slide" or "wrong root on surviving slide") {
                string xml = problem == "malformed surviving slide"
                    ? "<p:sld xmlns:p=\"" + presentationNamespace + "\"><p:cSld>"
                    : "<p:notes xmlns:p=\"" + presentationNamespace + "\"/>";
                byte[] malformed = Encoding.UTF8.GetBytes(xml);
                package.ReplacePart(secondPart, malformed, malformed.Length);
            } else {
                const string imageType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image";
                int renamed = problem == "escaped removed slide" ? 0 : 1;
                string originalPart = links[renamed].TargetPartName!;
                byte[] image = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9Y9ZlNUAAAAASUVORK5CYII=");
                package.CreateBinaryPart(photo, "image/png", image);
                package.AddRelationship(firstPart, imageType, "../media/shared-review.png", id: "rIdSharedReviewImage");
                package.AddRelationship(secondPart, imageType, "../media/shared-review.png", id: "rIdSharedReviewImage");

                string originalRelationships = OfficeOpcPartNames.GetRelationshipsPartName(originalPart);
                string aliasRelationships = OfficeOpcPartNames.GetRelationshipsPartName(aliased);
                package.CreateBinaryPart(aliased, package.GetContentType(originalPart), package.ReadPartBytes(originalPart));
                package.CreateBinaryPart(aliasRelationships, OfficeOpcEditablePackage.RelationshipContentType, package.ReadPartBytes(originalRelationships));
                package.DeletePart(originalPart);
                package.DeletePart(originalRelationships);
                OfficeXmlTree mainRelationships = package.GetRelationships(main);
                for (int node = mainRelationships.FindChild(mainRelationships.Root, relationships, "Relationship"); node != OfficeXmlTree.NoNode;
                     node = mainRelationships.FindNextSibling(node, relationships, "Relationship")) {
                    if (mainRelationships.GetAttribute(node, none, "Id") != links[renamed].Id) continue;
                    mainRelationships.SetAttribute(node, none, "Target", "slides/slide%2520alias.xml");
                    break;
                }
            }

            using var changed = new MemoryStream();
            package.Save(changed);
            byte[] source = changed.ToArray();
            using var actual = PowerPointDocument.Load(new MemoryStream(source, writable: false));
            if (problem is "escaped shared image owner" or "escaped removed slide") {
                actual.RemoveSlide(0);
                Assert.Single(actual.Slides);
                using var saved = OfficeOpcEditablePackage.Open(new MemoryStream(actual.ToBytes(), writable: false));
                Assert.True(saved.PartExists(photo));
                Assert.Equal(problem == "escaped shared image owner", saved.PartExists(aliased));
            } else {
                int before = actual.Slides.Count;
                Assert.Throws<InvalidDataException>(() => actual.RemoveSlide(0));
                Assert.Equal(before, actual.Slides.Count);
                Assert.Equal(source, actual.CapturePackageBytes());
            }
        }

        [Fact]
        public void RemovingCommentedSlideReconcilesClassicAndModernAuthors() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide removed = presentation.AddSlide();
            PowerPointSlide retained = presentation.AddSlide();
            var alice = new PowerPointCommentAuthor("Alice", "A");
            var bob = new PowerPointCommentAuthor("Bob", "B");
            PowerPointClassicComment removedClassic = presentation.AddClassicComment(
                removed, alice, "Removed first");
            PowerPointClassicComment surviving = presentation.AddClassicComment(
                retained, alice, "Surviving");
            presentation.AddClassicComment(removed, alice, "Removed last");
            PowerPointModernComment modern = presentation.AddModernComment(
                removed, bob, "Modern removed");
            PowerPointModernCommentReply removedReply = modern.AddReply(
                alice, "Modern reply removed");

            presentation.RemoveSlide(0);

            Assert.Throws<InvalidOperationException>(() => removedClassic.Text = "Detached");
            Assert.Throws<InvalidOperationException>(() => modern.Status =
                PowerPointModernCommentStatus.Resolved);
            Assert.Throws<InvalidOperationException>(() => removedReply.Text = "Detached");
            Assert.Equal(surviving.Index,
                GetClassicAuthor(presentation, "Alice").LastIndex!.Value);
            PowerPointPackageFixture.Inspect(presentation, savedPackage =>
                Assert.Empty(savedPackage.PresentationPart!.Parts
                    .Select(pair => pair.OpenXmlPart)
                    .OfType<PowerPointAuthorsPart>()));
            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            Assert.NotEmpty(presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Theory]
        [InlineData("")]
        [InlineData("<!-- retained -->")]
        [InlineData("<![CDATA[ ]]>")]
        [InlineData("<p188:extLst><p188:ext uri=\"urn:fixture\"><p188:author id=\"decoy\" /></p188:ext></p188:extLst>")]
        public void RemovingTheLastModernCommentPrunesOnlyAnEmptyAuthorPart(string extraMarkup) {
            using var source = PowerPointDocument.Create();
            PowerPointSlide reviewed = source.AddSlide();
            source.AddModernComment(reviewed, new PowerPointCommentAuthor("Reviewer", "R"), "Review");
            const string authorPartName = "ppt/authors.xml";
            byte[] decorated = PowerPointUnchangedSaveTests.Rewrite(source.ToBytes(), authorPartName, xml =>
                xml.Insert(xml.LastIndexOf("</", StringComparison.Ordinal), "\n  " + extraMarkup + "\n"));
            using var presentation = PowerPointDocument.Load(new MemoryStream(decorated, writable: false));

            presentation.RemoveSlide(0);
            PowerPointSlide appended = presentation.AddSlide();
            byte[] saved = presentation.ToBytes();

            IReadOnlyDictionary<string, byte[]> parts = PowerPointUnchangedSaveTests.ReadParts(saved);
            if (extraMarkup.Length == 0) {
                Assert.DoesNotContain(authorPartName, parts.Keys);
            } else {
                XDocument authors = XDocument.Load(new MemoryStream(parts[authorPartName]));
                XNamespace ns = authors.Root!.Name.Namespace;
                Assert.Empty(authors.Root.Elements(ns + "author"));
                Assert.Contains(extraMarkup, Encoding.UTF8.GetString(parts[authorPartName]));
            }
            const string mainRelationships = "ppt/_rels/presentation.xml.rels";
            string slideRelationshipPart = OfficeOpcPartNames.GetRelationshipsPartName(appended.PartRef.Name).TrimStart('/');
            Assert.Contains(XDocument.Load(new MemoryStream(parts[mainRelationships])).Root!.Elements(),
                relationship => (string?)relationship.Attribute("Target") == appended.PartRef.Name);
            XElement layoutRelationship = Assert.Single(XDocument.Load(new MemoryStream(parts[slideRelationshipPart])).Root!.Elements());
            Assert.Equal(appended.Layout!.PartRef.Name, (string?)layoutRelationship.Attribute("Target"));
        }

        [Fact]
        public void ModernCommentMutation_PreservesAbsentOptionalAuthorIdentity() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            presentation.AddModernComment(slide,
                new PowerPointCommentAuthor("Imported", "I"), "Review");
            PowerPointPartRef authors = PowerPointPackageFixture.ModernAuthors(presentation);
            OfficeXmlNode author = PowerPointDocument.ModernReviewChildren(authors.Root, "author").Single();
            author.RemoveAttribute("userId");
            author.RemoveAttribute("providerId");
            author.RemoveAttribute("initials");
            string? id = author.Attribute("id");
            authors.MarkEdited();
            PowerPointModernComment comment = Assert.Single(
                presentation.GetModernComments(slide));

            Assert.Equal("I", comment.Author.Initials);

            comment.SetAuthor(comment.Author);

            OfficeXmlNode retained = PowerPointDocument.ModernReviewChildren(authors.Root, "author").Single();
            Assert.Equal(id, retained.Attribute("id"));
            Assert.Null(retained.Attribute("initials"));
            Assert.Null(retained.Attribute("userId"));
            Assert.Null(retained.Attribute("providerId"));
        }

        [Fact]
        public void ClassicCommentMutation_PreservesEmptyImportedInitials() {
            using var seed = PowerPointDocument.Create();
            seed.AddClassicComment(seed.AddSlide(), new PowerPointCommentAuthor("Imported", "I"), "Review");
            using var fixture = EditableFixture(seed.ToBytes());
            uint id;
            using (PresentationDocument package = PresentationDocument.Open(fixture, true)) {
                P.CommentAuthor stored = package.PresentationPart!.CommentAuthorsPart!.CommentAuthorList!
                    .Elements<P.CommentAuthor>().Single();
                stored.Initials = string.Empty;
                id = stored.Id!.Value;
            }
            fixture.Position = 0;
            using var presentation = PowerPointDocument.Load(fixture);
            PowerPointClassicComment comment = Assert.Single(presentation.GetClassicComments(presentation.Slides[0]));
            uint index = comment.Index;

            PowerPointCommentAuthor imported = comment.Author;
            Assert.Equal("I", imported.Initials);

            comment.SetAuthor(imported);

            using var saved = PresentationDocument.Open(new MemoryStream(presentation.ToBytes(), writable: false), false);
            P.CommentAuthor retained = Assert.Single(saved.PresentationPart!.CommentAuthorsPart!
                .CommentAuthorList!.Elements<P.CommentAuthor>());
            Assert.Equal(id, retained.Id!.Value);
            Assert.Equal(string.Empty, retained.Initials!.Value);
            Assert.Equal(index, comment.Index);
        }

        [Fact]
        public void ClassicCommentMutation_ReusesFreeAuthorIdWhenMaximumIsOccupied() {
            using var seed = PowerPointDocument.Create();
            seed.AddSlide();
            using var fixture = EditableFixture(seed.ToBytes());
            using (PresentationDocument package = PresentationDocument.Open(fixture, true)) {
                CommentAuthorsPart authorsPart = package.PresentationPart!.AddNewPart<CommentAuthorsPart>();
                authorsPart.CommentAuthorList = new P.CommentAuthorList(
                    new P.CommentAuthor { Id = uint.MaxValue, Name = "Maximum", Initials = "M", LastIndex = 0U, ColorIndex = 0U });
            }
            fixture.Position = 0;
            using var presentation = PowerPointDocument.Load(fixture);
            PowerPointSlide slide = presentation.Slides[0];

            presentation.AddClassicComment(slide,
                new PowerPointCommentAuthor("Available", "A"), "Review");

            Assert.Equal(0U, GetClassicAuthor(presentation, "Available").Id!.Value);
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void ClassicCommentMutation_ReusesFreeIndexAfterUInt32Maximum() {
            using var seed = PowerPointDocument.Create();
            var author = new PowerPointCommentAuthor("Reviewer", "R");
            seed.AddClassicComment(seed.AddSlide(), author, "Maximum");
            using var fixture = EditableFixture(seed.ToBytes());
            using (PresentationDocument package = PresentationDocument.Open(fixture, true)) {
                ReadSdkComment(package).Index = uint.MaxValue;
                package.PresentationPart!.CommentAuthorsPart!.CommentAuthorList!
                    .Elements<P.CommentAuthor>().Single().LastIndex = uint.MaxValue;
            }
            fixture.Position = 0;
            using var presentation = PowerPointDocument.Load(fixture);
            PowerPointSlide slide = presentation.Slides[0];
            presentation.AddClassicComment(slide, author, "Gap");

            Assert.Equal(new[] { 0U, (uint)uint.MaxValue }, presentation.GetClassicComments(slide)
                .Select(comment => comment.Index).OrderBy(index => index));
            Assert.Equal(uint.MaxValue, GetClassicAuthor(presentation, "Reviewer").LastIndex!.Value);
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void ClassicCommentMutation_AllocatesWithinBinaryIndexRange() {
            using var seed = PowerPointDocument.Create();
            var author = new PowerPointCommentAuthor("Reviewer", "R");
            seed.AddClassicComment(seed.AddSlide(), author, "Maximum");
            using var fixture = EditableFixture(seed.ToBytes());
            using (PresentationDocument package = PresentationDocument.Open(fixture, true)) {
                ReadSdkComment(package).Index = int.MaxValue;
                package.PresentationPart!.CommentAuthorsPart!.CommentAuthorList!
                    .Elements<P.CommentAuthor>().Single().LastIndex = int.MaxValue;
            }
            fixture.Position = 0;
            using var presentation = PowerPointDocument.Load(fixture);
            PowerPointSlide slide = presentation.Slides[0];
            presentation.AddClassicComment(slide, author, "Gap");

            Assert.Equal(new[] { 0U, (uint)int.MaxValue }, presentation.GetClassicComments(slide)
                .Select(comment => comment.Index).OrderBy(index => index));
            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
        }

        [Theory]
        [InlineData("nul\0text")]
        [InlineData("control\u0001text")]
        public void ClassicCommentMutation_RejectsBinaryIncompatibleText(
            string invalidText) {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            var author = new PowerPointCommentAuthor("Reviewer", "R");

            Assert.Throws<ArgumentException>(() =>
                presentation.AddClassicComment(slide, author, invalidText));
            Assert.Empty(presentation.GetClassicComments(slide));

            PowerPointClassicComment comment = presentation.AddClassicComment(
                slide, author, "Valid");
            Assert.Throws<ArgumentException>(() => comment.Text = invalidText);
            Assert.Equal("Valid", comment.Text);
        }

        [Fact]
        public void ClassicCommentMutation_RejectsTextAboveBinaryLimit() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            var author = new PowerPointCommentAuthor("Reviewer", "R");
            string invalidText = new string('x', 32001);

            Assert.Throws<ArgumentException>(() =>
                presentation.AddClassicComment(slide, author, invalidText));
            PowerPointClassicComment comment = presentation.AddClassicComment(
                slide, author, "Valid");
            Assert.Throws<ArgumentException>(() => comment.Text = invalidText);
            Assert.Equal("Valid", comment.Text);
        }

        [Fact]
        public void ClassicCommentMutation_RejectsBinaryIncompatibleAuthors() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointCommentAuthor longName = new(new string('n', 53), "N");
            PowerPointCommentAuthor longInitials = new("Name",
                new string('i', 53));
            Assert.Throws<ArgumentException>(() =>
                new PowerPointCommentAuthor("Name\0Suffix", "N"));

            Assert.Throws<ArgumentException>(() =>
                presentation.AddClassicComment(slide, longName, "Review"));
            Assert.Throws<ArgumentException>(() =>
                presentation.AddClassicComment(slide, longInitials, "Review"));
            Assert.Empty(presentation.GetClassicComments(slide));

            PowerPointClassicComment comment = presentation.AddClassicComment(
                slide, new PowerPointCommentAuthor("Valid", "V"), "Review");
            Assert.Throws<ArgumentException>(() => comment.SetAuthor(longName));
            Assert.Equal("Valid", comment.Author.Name);
        }

        [Fact]
        public void ClassicCommentMutation_RejectsPositionsOutsideBinaryRange() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            var author = new PowerPointCommentAuthor("Reviewer", "R");

            Assert.Throws<ArgumentOutOfRangeException>(() =>
                presentation.AddClassicComment(slide, author, "Review",
                    global::OfficeIMO.OfficeLength.Points(((long)int.MaxValue + 1L) / 8D), global::OfficeIMO.OfficeLength.Zero));
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                presentation.AddClassicComment(slide, author, "Review",
                    global::OfficeIMO.OfficeLength.Zero, global::OfficeIMO.OfficeLength.Points(((long)int.MinValue - 1L) / 8D)));
            Assert.Empty(presentation.GetClassicComments(slide));

            PowerPointClassicComment comment = presentation.AddClassicComment(
                slide, author, "Valid", global::OfficeIMO.OfficeLength.Points(10 / 8D), global::OfficeIMO.OfficeLength.Points(20 / 8D));
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                comment.X = global::OfficeIMO.OfficeLength.Emus(long.MaxValue));
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                comment.Y = global::OfficeIMO.OfficeLength.Emus(long.MinValue));
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(10 / 8D), comment.X);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(20 / 8D), comment.Y);
        }

        [Fact]
        public void ModernCommentMutation_RejectsPositionsOutsideDrawingRange() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            var author = new PowerPointCommentAuthor("Reviewer", "R");

            Assert.Throws<ArgumentOutOfRangeException>(() =>
                presentation.AddModernComment(slide, author, "Review",
                    x: global::OfficeIMO.OfficeLength.Emus(long.MaxValue)));
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                presentation.AddModernComment(slide, author, "Review",
                    y: global::OfficeIMO.OfficeLength.Emus(long.MinValue)));
            Assert.Empty(GetModernAuthorNames(presentation));
            Assert.Empty(presentation.GetModernComments(slide));

            PowerPointModernComment comment = presentation.AddModernComment(
                slide, author, "Valid", x: global::OfficeIMO.OfficeLength.Emus(10L), y: global::OfficeIMO.OfficeLength.Emus(20L));
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                comment.X = global::OfficeIMO.OfficeLength.Emus(long.MaxValue));
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                comment.Y = global::OfficeIMO.OfficeLength.Emus(long.MinValue));
            Assert.Equal(10L, comment.X.ToEmus());
            Assert.Equal(20L, comment.Y.ToEmus());
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void ModernCommentCoordinateGettersDoNotMaterializeMissingPosition() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointModernComment comment = presentation.AddModernComment(
                slide, new PowerPointCommentAuthor("Reviewer", "R"),
                "Positionless");
            PowerPointPartRef part = PowerPointPackageFixture.ModernComments(slide);
            OfficeXmlNode commentNode = PowerPointDocument.ModernReviewChildren(part.Root, "cm").Single();
            PowerPointDocument.ModernReviewChild(commentNode, "pos").Remove();
            part.MarkEdited();

            Assert.Equal(0L, comment.X.ToEmus());
            Assert.Equal(0L, comment.Y.ToEmus());
            Assert.True(PowerPointDocument.ModernReviewChild(commentNode, "pos").IsNone);

            comment.X = global::OfficeIMO.OfficeLength.Emus(12L);
            Assert.Equal(12L, comment.X.ToEmus());
            Assert.Equal(0L, comment.Y.ToEmus());
            Assert.True(PowerPointDocument.ModernReviewChild(commentNode, "pos").Exists);
        }

        [Fact]
        public void ModernReplyMutationRejectsDetachedReplyList() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            var author = new PowerPointCommentAuthor("Reviewer", "R");
            PowerPointModernComment comment = presentation.AddModernComment(
                slide, author, "Review");
            PowerPointModernCommentReply reply = comment.AddReply(author,
                "Reply");
            PowerPointPartRef part = PowerPointPackageFixture.ModernComments(slide);
            OfficeXmlNode commentNode = PowerPointDocument.ModernReviewChildren(part.Root, "cm").Single();
            OfficeXmlNode replyList = PowerPointDocument.ModernReviewChild(commentNode, "replyLst");
            Assert.True(replyList.Exists);
            replyList.Remove();
            part.MarkEdited();

            Assert.Equal(replyList, PowerPointDocument.ModernReviewChild(replyList, "reply").Parent);
            Assert.Throws<InvalidOperationException>(() => reply.Text = "Detached");
            Assert.Throws<InvalidOperationException>(() => reply.Status =
                PowerPointModernCommentStatus.Resolved);
            Assert.Throws<InvalidOperationException>(() =>
                reply.SetAuthor(new PowerPointCommentAuthor("Other", "O")));
        }

        [Fact]
        public void ModernComments_CreateEditReplyReassignRemove_AndRoundTripPptx() {
            using var stream = new MemoryStream();
            using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
                PowerPointSlide slide = presentation.AddSlide();
                var alice = new PowerPointCommentAuthor("Alice Reviewer", "AR",
                    "alice@example.test", "OfficeIMO");
                var bob = new PowerPointCommentAuthor("Bob Reviewer", "BR",
                    "bob@example.test", "OfficeIMO");
                PowerPointModernComment comment = presentation.AddModernComment(slide,
                    alice, "Modern review", PowerPointModernCommentStatus.Active,
                    global::OfficeIMO.OfficeLength.Emus(123), global::OfficeIMO.OfficeLength.Emus(456), new DateTime(2026, 8, 1, 10, 0, 0, DateTimeKind.Utc));
                PowerPointModernCommentReply reply = comment.AddReply(bob, "Initial reply");
                PowerPointModernCommentReply removed = comment.AddReply(alice, "Remove reply");

                comment.Text = "Updated modern review";
                comment.Status = PowerPointModernCommentStatus.Resolved;
                comment.X = global::OfficeIMO.OfficeLength.Emus(321);
                comment.SetAuthor(bob);
                reply.Text = "Updated reply";
                reply.Status = PowerPointModernCommentStatus.Closed;
                removed.Remove();

                Assert.Equal("Bob Reviewer", comment.Author.Name);
                Assert.Equal("Bob Reviewer", reply.Author.Name);
                Assert.Single(comment.Replies);
                Assert.Contains(presentation.AnalyzeLegacyPptWrite().Findings,
                    finding => finding.Code == "ppt-write-modern-comments");
                PowerPointFeatureFinding finding = presentation.InspectFeatures().Features
                    .Single(item => item.Name == "Comments");
                Assert.Equal(OfficeFeatureSupportLevel.Editable, finding.SupportLevel);
                presentation.Save();
            }

            stream.Position = 0;
            using PowerPointDocument reopened = PowerPointDocument.Load(stream);
            PowerPointModernComment current = Assert.Single(
                reopened.GetModernComments(reopened.Slides[0]));
            Assert.Equal("Updated modern review", current.Text);
            Assert.Equal(PowerPointModernCommentStatus.Resolved, current.Status);
            Assert.Equal(321, current.X.ToEmus());
            PowerPointModernCommentReply currentReply = Assert.Single(current.Replies);
            Assert.Equal("Updated reply", currentReply.Text);
            Assert.Equal(PowerPointModernCommentStatus.Closed, currentReply.Status);
            PowerPointReviewReport report = reopened.InspectReviewComments();
            Assert.Equal(2, report.ModernCount);
            Assert.Empty(reopened.ValidateWithSchema());
            Assert.Empty(PowerPointPackageFixture.Validate(reopened));

            current.Remove();
            Assert.Empty(reopened.GetModernComments(reopened.Slides[0]));
        }

        [Fact]
        public void ModernCommentMutation_RejectsXmlInvalidText() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            var author = new PowerPointCommentAuthor("Reviewer", "R",
                "reviewer@example.test", "OfficeIMO");

            Assert.Throws<ArgumentException>(() =>
                presentation.AddModernComment(slide, author, "Bad\0text"));
            PowerPointModernComment comment = presentation.AddModernComment(
                slide, author, "Valid");
            PowerPointModernCommentReply reply = comment.AddReply(author,
                "Valid reply");
            Assert.Throws<ArgumentNullException>(() =>
                comment.Created = null);
            Assert.Throws<ArgumentNullException>(() =>
                reply.Created = null);
            Assert.Throws<ArgumentException>(() => comment.Text = "Bad\u0001text");
            Assert.Throws<ArgumentException>(() => reply.Text = "Bad\u000Btext");
            Assert.Throws<ArgumentException>(() =>
                comment.AddReply(author, "Bad\u000Ctext"));
            Assert.Equal("Valid", comment.Text);
            Assert.Equal("Valid reply", reply.Text);
            Assert.NotNull(comment.Created);
            Assert.NotNull(reply.Created);
            Assert.Single(comment.Replies);
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void ModernCommentMutation_RejectsOversizedAndNewlineAmplifiedTextBeforeAllocation() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            var author = new PowerPointCommentAuthor("Alice Reviewer", "AR");
            string tooLong = new string('x', 32001);
            string tooManyParagraphs = string.Join("\n",
                Enumerable.Repeat("x", 1025));

            Assert.Throws<ArgumentException>(() =>
                presentation.AddModernComment(slide, author, tooLong));
            Assert.Throws<ArgumentException>(() =>
                presentation.AddModernComment(slide, author, tooManyParagraphs));

            Assert.Empty(presentation.GetModernComments(slide));
        }

        [Fact]
        public void ModernCommentMutation_RejectsInvalidStatusBeforeAuthorCreation() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            var alice = new PowerPointCommentAuthor("Alice", "A",
                "alice@example.test", "OfficeIMO");

            Assert.Throws<ArgumentOutOfRangeException>(() =>
                presentation.AddModernComment(slide, alice, "Review",
                    (PowerPointModernCommentStatus)999));

            Assert.Empty(GetModernAuthorNames(presentation));
            Assert.Empty(presentation.GetModernComments(slide));
            Assert.DoesNotContain(presentation.AnalyzeLegacyPptWrite().Findings,
                finding => finding.Code == "ppt-write-modern-comments");

            PowerPointModernComment comment = presentation.AddModernComment(
                slide, alice, "Valid review");
            var bob = new PowerPointCommentAuthor("Bob", "B",
                "bob@example.test", "OfficeIMO");
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                comment.AddReply(bob, "Reply",
                    (PowerPointModernCommentStatus)999));
            Assert.Equal(new[] { "Alice" }, GetModernAuthorNames(presentation));
            Assert.Empty(comment.Replies);
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void CommentAuthor_RejectsXmlInvalidIdentityFields() {
            Assert.Throws<ArgumentException>(() =>
                new PowerPointCommentAuthor("Bad\u0001name"));
            Assert.Throws<ArgumentException>(() =>
                new PowerPointCommentAuthor("Name", "B\u0001"));
            Assert.Throws<ArgumentException>(() =>
                new PowerPointCommentAuthor("Name", "N", "bad\u0001user"));
            Assert.Throws<ArgumentException>(() =>
                new PowerPointCommentAuthor("Name", "N", "user",
                    "bad\u0001provider"));
        }

        [Fact]
        public void CommentMutation_RejectsForeignSlidesAndEmptyText() {
            using PowerPointDocument first = PowerPointDocument.Create();
            using PowerPointDocument second = PowerPointDocument.Create();
            PowerPointSlide foreign = second.AddSlide();
            var author = new PowerPointCommentAuthor("Reviewer");

            Assert.Throws<ArgumentException>(() =>
                first.AddClassicComment(foreign, author, "Review"));
            Assert.Throws<ArgumentException>(() =>
                first.AddModernComment(foreign, author, "Review"));
            Assert.Throws<ArgumentException>(() =>
                first.AddClassicComment(first.AddSlide(), author, " "));
        }

        [Fact]
        public void CommentAuthor_GeneratesUnicodeScalarInitialsThatRoundTrip() {
            const string supplementaryCjk = "\U00020000";
            var emojiAuthor = new PowerPointCommentAuthor("😀 Reviewer");
            var cjkAuthor = new PowerPointCommentAuthor(supplementaryCjk + " Reviewer");

            Assert.Equal("😀R", emojiAuthor.Initials);
            Assert.Equal(supplementaryCjk + "R", cjkAuthor.Initials);

            using var stream = new MemoryStream();
            using (PowerPointDocument presentation =
                   PowerPointDocument.Create(stream)) {
                PowerPointSlide slide = presentation.AddSlide();
                presentation.AddClassicComment(slide, emojiAuthor, "Emoji author");
                presentation.AddModernComment(slide, cjkAuthor, "CJK author");
                presentation.Save();
            }

            stream.Position = 0;
            using PowerPointDocument reopened = PowerPointDocument.Load(stream);
            Assert.Equal("😀R", Assert.Single(reopened.GetClassicComments(
                reopened.Slides[0])).Author.Initials);
            Assert.Equal(supplementaryCjk + "R", Assert.Single(
                reopened.GetModernComments(reopened.Slides[0])).Author.Initials);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ModernThreadEditingAndSavingKeepThePackageMounted() {
            using var source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide();
            var author = new PowerPointCommentAuthor("Reviewer", "R");
            PowerPointModernComment comment = source.AddModernComment(slide, author, "Original");
            PowerPointModernCommentReply reply = comment.AddReply(author, "Reply");
            comment.Text = "First line\nSecond line";
            reply.Status = PowerPointModernCommentStatus.Resolved;
            comment.X = OfficeLength.Points(27);
            using var reopened = PowerPointDocument.Load(new MemoryStream(source.ToBytes(), writable: false));

            PowerPointModernComment saved = Assert.Single(reopened.GetModernComments(reopened.Slides[0]));
            Assert.Equal(comment.Id, saved.Id);
            Assert.Equal(comment.Text, saved.Text);
            Assert.Equal(comment.X, saved.X);
            Assert.Equal(PowerPointModernCommentStatus.Resolved, Assert.Single(saved.Replies).Status);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ModernCommentMutation_RemovesUnusedAuthorMetadata() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            var alice = new PowerPointCommentAuthor("Alice", "A");
            var bob = new PowerPointCommentAuthor("Bob", "B");
            PowerPointModernComment comment = presentation.AddModernComment(
                slide, alice, "Review");
            PowerPointModernCommentReply reply = comment.AddReply(alice, "Reply");

            comment.SetAuthor(bob);
            Assert.Equal(new[] { "Alice", "Bob" }, GetModernAuthorNames(presentation));
            reply.SetAuthor(bob);
            Assert.Equal(new[] { "Bob" }, GetModernAuthorNames(presentation));

            comment.Remove();
            Assert.Empty(GetModernAuthorNames(presentation));
            PowerPointPackageFixture.Inspect(presentation, savedPackage =>
                Assert.DoesNotContain(savedPackage.PresentationPart!.Parts,
                    pair => pair.OpenXmlPart is PowerPointAuthorsPart));
            Assert.Empty(presentation.GetModernComments(slide));
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void ModernCommentMutation_PreservesProducerMetadataWhenRemovingLastComment() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointModernComment comment = presentation.AddModernComment(
                slide, new PowerPointCommentAuthor("Reviewer", "R"),
                "Review");
            PowerPointPartRef part = PowerPointPackageFixture.ModernComments(slide);
            part.Root.Append(PowerPointPackageFixture.ReadNode(new OpenXmlUnknownElement(
                "vendor", "producerData", "urn:officeimo:test:comments")));
            part.MarkEdited();
            byte[] original = part.Root.OuterXml();

            Assert.Throws<NotSupportedException>(() => comment.Remove());

            Assert.Equal(original, part.Root.OuterXml());
            Assert.Equal(part, PowerPointPackageFixture.ModernComments(slide));
            Assert.Single(presentation.GetModernComments(slide));
            Assert.Equal(new[] { "Reviewer" },
                GetModernAuthorNames(presentation));
        }

        [Fact]
        public void ModernCommentText_RejectsRichBodyReplacementWithoutMutation() {
            var comment = new P188.Comment();
            var body = new P188.TextBodyType(new A.BodyProperties(),
                new A.ListStyle());
            body.Append(
                new A.Paragraph(new A.Run(new A.Text("First")),
                    new A.Break(), new A.Run(new A.Text("Second"))),
                new A.Paragraph(new A.Run(new A.Text("Third"))));
            comment.Append(body);

            OfficeXmlNode node = PowerPointPackageFixture.ReadNode(comment);
            Assert.Equal("First\nSecond\nThird", PowerPointDocument.GetModernCommentText(node));
            byte[] original = node.OuterXml();

            Assert.Throws<NotSupportedException>(() => PowerPointDocument.SetModernCommentText(node, "Alpha\r\n\r\nBeta"));

            Assert.Equal(original, node.OuterXml());
            Assert.Equal("First\nSecond\nThird", PowerPointDocument.GetModernCommentText(node));
        }

        [Fact]
        public void RichModernCommentBodyIsPreservedAndReportedAsNonEditable() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointModernComment comment = presentation.AddModernComment(
                slide, new PowerPointCommentAuthor("Reviewer", "R"),
                "Plain");
            PowerPointPartRef part = PowerPointPackageFixture.ModernComments(slide);
            OfficeXmlNode commentNode = PowerPointDocument.ModernReviewChildren(part.Root, "cm").Single();
            OfficeXmlNode body = PowerPointDocument.ModernReviewChild(commentNode, "txBody");
            body.RemoveChildren(OfficeXmlNamespaces.DrawingML, "p");
            body.Append(PowerPointPackageFixture.ReadNode(new A.Paragraph(
                new A.Run(new A.RunProperties { Bold = true }, new A.Text("Rich")),
                new A.Run(new A.RunProperties { Italic = true }, new A.Text(" body")))));
            part.MarkEdited();
            byte[] original = body.OuterXml();

            PowerPointFeatureFinding finding = Assert.Single(presentation
                .InspectFeatures().FindFeatures("Comments"));
            Assert.Equal(OfficeFeatureSupportLevel.Preserved,
                finding.SupportLevel);
            Assert.Throws<NotSupportedException>(() =>
                comment.Text = "Replacement");
            Assert.Equal(original, body.OuterXml());
        }

        private static string[] GetModernAuthorNames(PowerPointDocument presentation) {
            using var saved = PresentationDocument.Open(new MemoryStream(presentation.ToBytes(), writable: false), false);
            return saved.PresentationPart!.Parts.Select(pair => pair.OpenXmlPart)
                .OfType<PowerPointAuthorsPart>()
                .SelectMany(part => part.AuthorList?.Elements<P188.Author>() ?? Enumerable.Empty<P188.Author>())
                .Select(author => author.Name?.Value ?? string.Empty)
                .OrderBy(name => name, StringComparer.Ordinal)
                .ToArray();
        }

        private static P.CommentAuthor GetClassicAuthor(PowerPointDocument presentation, string name) {
            using var saved = PresentationDocument.Open(new MemoryStream(presentation.ToBytes(), writable: false), false);
            return saved.PresentationPart!.CommentAuthorsPart!.CommentAuthorList!.Elements<P.CommentAuthor>()
                .Single(author => author.Name?.Value == name);
        }

        private static P.Comment ReadSdkComment(PresentationDocument package) =>
            package.PresentationPart!.SlideParts.Single().SlideCommentsPart!.CommentList!.Elements<P.Comment>().Single();

        private static MemoryStream EditableFixture(byte[] bytes) {
            var fixture = new MemoryStream();
            fixture.Write(bytes, 0, bytes.Length);
            fixture.Position = 0;
            return fixture;
        }
    }
}
