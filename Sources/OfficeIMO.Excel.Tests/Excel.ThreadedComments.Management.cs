using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void ThreadedComments_InvalidXmlLeavesTheBoundCommentAndAuthorConsistent() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Review");

            Exception? invalidText = Record.Exception(() => sheet.AddThreadedComment("A1", "invalid\u0001text", "Reviewer"));
            Assert.True(invalidText is System.Xml.XmlException or ArgumentException, invalidText?.ToString());
            Assert.Empty(sheet.GetThreadedComments());

            ExcelThreadedCommentResult added = sheet.AddThreadedComment("A1", "Original", "Reviewer");
            Exception? invalidAuthor = Record.Exception(() => sheet.UpdateThreadedComment(new ExcelThreadedCommentUpdateOptions {
                Id = added.Id,
                Text = "Replacement",
                Author = "Invalid\u0001Author"
            }));
            Assert.True(invalidAuthor is System.Xml.XmlException or ArgumentException, invalidAuthor?.ToString());

            ExcelThreadedCommentInfo current = Assert.Single(sheet.GetThreadedComments());
            Assert.Equal("Original", current.Text);
            Assert.Equal("Reviewer", current.Author);
            using var snapshot = SdkPackageSnapshot.Open(document);
            WorksheetPart bound = snapshot.Worksheet("Review");
            var people = Assert.Single(Assert.Single(bound.GetParentParts().OfType<WorkbookPart>()).WorkbookPersonParts);
            using Stream peopleXml = people.GetStream(FileMode.Open, FileAccess.Read);
            using Stream commentsXml = Assert.Single(bound.WorksheetThreadedCommentsParts).GetStream(FileMode.Open, FileAccess.Read);
            XElement person = Assert.Single(XElement.Load(peopleXml).Elements());
            XElement comment = Assert.Single(XElement.Load(commentsXml).Elements());
            Assert.Equal("Reviewer", (string?)person.Attribute("displayName"));
            Assert.Equal(added.PersonId, (string?)person.Attribute("id"));
            Assert.Equal(added.PersonId, (string?)comment.Attribute("personId"));
            Assert.Equal("Original", Assert.Single(comment.Elements()).Value);
        }

        [Fact]
        public void ThreadedComments_CanBeReadUpdatedResolvedAndRemoved() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            const string rootId = "{10000000-0000-0000-0000-000000000001}";
            const string firstReplyId = "{10000000-0000-0000-0000-000000000002}";
            const string secondReplyId = "{10000000-0000-0000-0000-000000000003}";

            try {
                using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                    ExcelSheet sheet = document.AddSheet("Review");
                    sheet.Cell(2, 2).Value(1250d);
                    sheet.AddThreadedComment(new ExcelThreadedCommentOptions {
                        Address = "B2",
                        Text = "Please review.",
                        Author = "Reviewer",
                        Id = rootId,
                        Created = new DateTime(2026, 7, 16, 8, 0, 0, DateTimeKind.Utc)
                    });
                    sheet.ReplyToThreadedComment(
                        rootId,
                        "First reply.",
                        "Owner",
                        new DateTime(2026, 7, 16, 8, 5, 0, DateTimeKind.Utc),
                        firstReplyId);
                    sheet.ReplyToThreadedComment(rootId, "Second reply.", "Auditor", id: secondReplyId);

                    IReadOnlyList<ExcelThreadedCommentInfo> initial = sheet.GetThreadedComments();
                    Assert.Equal(3, initial.Count);
                    Assert.Equal("Reviewer", sheet.GetThreadedComment(rootId)!.Author);
                    Assert.Equal(rootId, sheet.GetThreadedComment(firstReplyId)!.ParentId);

                    ExcelThreadedCommentResult updated = sheet.UpdateThreadedComment(new ExcelThreadedCommentUpdateOptions {
                        Id = rootId,
                        Text = "Variance confirmed.",
                        Author = "Senior Reviewer",
                        Created = new DateTime(2026, 7, 16, 9, 0, 0, DateTimeKind.Utc),
                        Done = true
                    });
                    Assert.Equal("Senior Reviewer", updated.Author);
                    Assert.True(updated.Done);
                    Assert.True(sheet.GetThreadedComment(rootId)!.Done);
                    Assert.Equal("Variance confirmed.", sheet.GetThreadedComment(rootId)!.Text);

                    ExcelThreadedCommentResult reopened = sheet.SetThreadedCommentResolved(rootId, resolved: false);
                    Assert.False(reopened.Done);
                    document.Save();
                    Assert.Equal(ExcelSavePackageWriter.OwnedPackage, document.LastSaveDiagnostics.Writer);
                    Assert.Empty(document.DeferredPackageOpenings);
                }

                using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                    ExcelSheet sheet = document["Review"];
                    ExcelThreadedCommentInfo persistedRoot = sheet.GetThreadedComment(rootId)!;
                    Assert.Equal("Variance confirmed.", persistedRoot.Text);
                    Assert.Equal("Senior Reviewer", persistedRoot.Author);
                    Assert.Equal(new DateTime(2026, 7, 16, 9, 0, 0, DateTimeKind.Utc), persistedRoot.Created);
                    Assert.False(persistedRoot.Done);

                    ExcelFeatureReport report = document.InspectFeatures();
                    ExcelFeatureFinding finding = Assert.Single(report.FindFeatures("Threaded comments"));
                    Assert.Equal(OfficeFeatureSupportLevel.PartiallyEditable, finding.SupportLevel);
                    Assert.Equal(3, finding.Count);
                    Assert.Same(report, report.EnsureNoAdvancedFeatures());

                    Assert.Throws<InvalidOperationException>(() => sheet.RemoveThreadedComment(rootId, removeReplies: false));
                    Assert.True(sheet.RemoveThreadedComment(firstReplyId));
                    Assert.Equal(2, sheet.RemoveThreadedCommentsAt("B2"));
                    Assert.Empty(sheet.GetThreadedComments());
                    Assert.Empty(sheet.SdkWorksheetPart().WorksheetThreadedCommentsParts);
                    document.Save();
                }

                using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false);
                Assert.Empty(spreadsheet.WorkbookPart!.WorksheetParts.Single().WorksheetThreadedCommentsParts);
            } finally {
                TryDelete(filePath);
            }
        }

        [Fact]
        public void ThreadedComments_EditWithStrictRelationshipsAndTransitionalWorksheet() {
            using var input = new MemoryStream();
            using (var document = ExcelDocument.Create()) {
                document.AddSheet("Review").Cell(1, 1).Value("Example");
                document.Save(input);
            }

            const string transitional = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
            const string strict = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
            input.Position = 0;
            using (var package = new ZipArchive(input, ZipArchiveMode.Update, leaveOpen: true)) {
                foreach (string path in new[] { "_rels/.rels", "xl/_rels/workbook.xml.rels" }) {
                    ZipArchiveEntry entry = package.GetEntry(path)!;
                    XDocument relationships;
                    using (Stream stream = entry.Open()) relationships = XDocument.Load(stream);
                    foreach (XElement relationship in relationships.Root!.Elements()) {
                        string type = (string)relationship.Attribute("Type")!;
                        if (type == transitional + "officeDocument" || type == transitional + "worksheet") {
                            relationship.SetAttributeValue("Type", strict + type.Substring(transitional.Length));
                        }
                    }
                    entry.Delete();
                    using Stream replacement = package.CreateEntry(path).Open();
                    relationships.Save(replacement);
                }
            }

            input.Position = 0;
            using var output = new MemoryStream();
            using (var document = ExcelDocument.Load(input)) {
                Assert.True(document.IsPackageDeferred);
                ExcelSheet sheet = document["Review"];
                ExcelThreadedCommentResult result = sheet.AddThreadedComment("A1", "Initial", "Reviewer");
                Assert.Throws<InvalidOperationException>(() => sheet.AddThreadedComment(new ExcelThreadedCommentOptions {
                    Address = "A1", Text = "Duplicate", Id = result.Id
                }));
                sheet.UpdateThreadedComment(new ExcelThreadedCommentUpdateOptions { Id = result.Id, Text = "Edited" });
                document.Save(output);
                Assert.Empty(document.DeferredPackageOpenings);
            }

            output.Position = 0;
            using var reopened = ExcelDocument.Load(output);
            Assert.Equal("Edited", Assert.Single(reopened["Review"].GetThreadedComments()).Text);
        }

        [Fact]
        public void ThreadedComments_RejectDuplicateOrOrphanedConversationIds() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            const string rootIdWithoutBraces = "20000000-0000-0000-0000-000000000001";
            const string rootId = "{20000000-0000-0000-0000-000000000001}";
            const string replyId = "{20000000-0000-0000-0000-000000000002}";
            const string missingId = "{20000000-0000-0000-0000-000000000099}";

            try {
                using ExcelDocument document = ExcelDocument.Create(filePath);
                ExcelSheet sheet = document.AddSheet("Review");
                ExcelThreadedCommentResult root = sheet.AddThreadedComment(new ExcelThreadedCommentOptions {
                    Address = "C3",
                    Text = "Root",
                    Id = rootIdWithoutBraces
                });
                Assert.Equal(rootId, root.Id);

                Assert.Throws<InvalidOperationException>(() => sheet.AddThreadedComment(new ExcelThreadedCommentOptions {
                    Address = "C3",
                    Text = "Duplicate",
                    Id = rootId
                }));
                Assert.Throws<ArgumentException>(() => sheet.AddThreadedComment(new ExcelThreadedCommentOptions {
                    Address = "C3",
                    Text = "Orphan",
                    ParentId = missingId
                }));
                Assert.Throws<ArgumentException>(() => sheet.AddThreadedComment(new ExcelThreadedCommentOptions {
                    Address = "D3",
                    Text = "Wrong cell",
                    ParentId = rootId
                }));
                Assert.Throws<ArgumentException>(() => sheet.AddThreadedComment(new ExcelThreadedCommentOptions {
                    Address = "C3",
                    Text = "Invalid id",
                    Id = "not-a-guid"
                }));

                ExcelThreadedCommentResult reply = sheet.ReplyToThreadedComment(rootId, "Reply", id: replyId);
                Assert.True(reply.IsReply);
                Assert.Throws<ArgumentException>(() => sheet.ReplyToThreadedComment(replyId, "Nested reply"));
                Assert.Throws<KeyNotFoundException>(() => sheet.UpdateThreadedComment(new ExcelThreadedCommentUpdateOptions {
                    Id = missingId,
                    Text = "Missing"
                }));
            } finally {
                TryDelete(filePath);
            }
        }
    }
}
