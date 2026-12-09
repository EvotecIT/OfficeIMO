using DocumentFormat.OpenXml.Packaging;
using W15 = DocumentFormat.OpenXml.Office2013.Word;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void CommentAuthorsAreRecordedInThePeoplePart() {
            byte[] saved;
            using (var document = WordDocument.Create()) {
                WordParagraph paragraph = document.AddParagraph("Reviewed text");
                paragraph.AddComment("Alice Reviewer", "AR", "First");
                paragraph.AddComment("Alice Reviewer", "AR", "Second");
                paragraph.AddComment("Bob", "B", "Third");
                document.SetCommentAuthor("Bob", "bob@example.com", "AD");
                saved = document.ToBytes();
            }

            using (var package = WordprocessingDocument.Open(new MemoryStream(saved), false)) {
                W15.People people = package.MainDocumentPart!.WordprocessingPeoplePart!.People;
                var persons = people.Elements<W15.Person>().ToList();
                Assert.Equal(new[] { "Alice Reviewer", "Bob" }, persons.Select(person => person.Author!.Value));
                Assert.Equal("None", persons[0].PresenceInfo!.ProviderId!.Value);
                Assert.Equal("bob@example.com", persons[1].PresenceInfo!.UserId!.Value);
            }

            using var reloaded = WordDocument.Load(new MemoryStream(saved));
            WordCommentAuthor bob = Assert.Single(reloaded.CommentAuthors, author => author.Name == "Bob");
            Assert.Equal("AD", bob.ProviderId);
            reloaded.Comments[0].Author = "Carol";
            Assert.Contains(reloaded.CommentAuthors, author => author.Name == "Carol" && author.UserId == "Carol");
        }
    }
}
