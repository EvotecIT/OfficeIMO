using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        private static readonly XNamespace FormFieldW = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        private static XElement FormFieldParagraph(string name, string id, XElement typeData, string keyword, string? result, params XElement[] extraData) {
            XNamespace w = FormFieldW;
            var data = new XElement(w + "ffData", new XElement(w + "name", new XAttribute(w + "val", name)));
            data.Add(extraData);
            data.Add(typeData);
            var paragraph = new XElement(w + "p",
                new XElement(w + "r", new XElement(w + "t", "Label ")),
                new XElement(w + "bookmarkStart", new XAttribute(w + "id", id), new XAttribute(w + "name", name)),
                new XElement(w + "r", new XElement(w + "fldChar", new XAttribute(w + "fldCharType", "begin"), data)),
                new XElement(w + "r", new XElement(w + "instrText", new XAttribute(XNamespace.Xml + "space", "preserve"), " " + keyword + " ")));
            if (result != null) {
                paragraph.Add(
                    new XElement(w + "r", new XElement(w + "fldChar", new XAttribute(w + "fldCharType", "separate"))),
                    new XElement(w + "r", new XElement(w + "t", result)));
            }
            paragraph.Add(
                new XElement(w + "r", new XElement(w + "fldChar", new XAttribute(w + "fldCharType", "end"))),
                new XElement(w + "bookmarkEnd", new XAttribute(w + "id", id)));
            return paragraph;
        }

        private static XElement SavedDocumentXml(byte[] bytes) {
            using var archive = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
            using Stream stream = archive.GetEntry("word/document.xml")!.Open();
            return XDocument.Load(stream).Root!;
        }

        [Fact]
        public void LegacyFormFieldsInWordMarkupAreReadAndFilled() {
            XNamespace w = FormFieldW;
            var fixture = new MemoryStream();
            using (FileStream file = File.OpenRead(Path.Combine(_directoryDocuments, "EmptyDocument.docx"))) file.CopyTo(fixture);
            using (var package = new ZipArchive(fixture, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = package.GetEntry("word/document.xml")!;
                XDocument xml;
                using (Stream input = entry.Open()) xml = XDocument.Load(input);
                XElement body = xml.Root!.Element(w + "body")!;
                XElement[] paragraphs = {
                    FormFieldParagraph("Surname", "10", new XElement(w + "textInput",
                        new XElement(w + "default", new XAttribute(w + "val", "Unknown")),
                        new XElement(w + "maxLength", new XAttribute(w + "val", "10")),
                        new XElement(w + "format", new XAttribute(w + "val", "UPPERCASE"))), "FORMTEXT", "Unknown",
                        new XElement(w + "enabled"), new XElement(w + "calcOnExit", new XAttribute(w + "val", "0"))),
                    FormFieldParagraph("Agree", "11", new XElement(w + "checkBox",
                        new XElement(w + "size", new XAttribute(w + "val", "24")),
                        new XElement(w + "default", new XAttribute(w + "val", "0")),
                        new XElement(w + "checked")), "FORMCHECKBOX", null, new XElement(w + "enabled")),
                    FormFieldParagraph("Colour", "12", new XElement(w + "ddList",
                        new XElement(w + "result", new XAttribute(w + "val", "1")),
                        new XElement(w + "listEntry", new XAttribute(w + "val", "Red")),
                        new XElement(w + "listEntry", new XAttribute(w + "val", "Green")),
                        new XElement(w + "listEntry", new XAttribute(w + "val", "Blue"))), "FORMDROPDOWN", null,
                        new XElement(w + "enabled", new XAttribute(w + "val", "0")), new XElement(w + "calcOnExit"))
                };
                XElement? sectionProperties = body.Element(w + "sectPr");
                if (sectionProperties != null) sectionProperties.AddBeforeSelf(paragraphs);
                else body.Add(paragraphs);
                entry.Delete();
                using Stream output = package.CreateEntry("word/document.xml").Open();
                xml.Save(output, SaveOptions.DisableFormatting);
            }
            fixture.Position = 0;

            byte[] saved;
            using (WordDocument document = WordDocument.Load(fixture)) {
                IReadOnlyList<WordFormField> fields = document.FormFields;
                Assert.Equal(new[] { WordFormFieldType.Text, WordFormFieldType.CheckBox, WordFormFieldType.DropDown }, fields.Select(field => field.Type));

                WordFormField surname = document.GetFormField("surname")!;
                Assert.Equal("Surname", surname.Name);
                Assert.Equal("Unknown", surname.DefaultText);
                Assert.Equal("Unknown", surname.Text);
                Assert.Equal(10, surname.MaxLength);
                Assert.Equal("UPPERCASE", surname.TextFormat);
                Assert.Equal(WordFormFieldTextType.Regular, surname.TextType);
                Assert.True(surname.Enabled);
                Assert.False(surname.CalculateOnExit);

                WordFormField agree = fields[1];
                Assert.True(agree.IsChecked);
                Assert.False(agree.DefaultChecked);
                Assert.Equal(12, agree.CheckBoxSize?.ToPoints());
                Assert.Throws<InvalidOperationException>(() => agree.Text);

                WordFormField colour = fields[2];
                Assert.Equal(new[] { "Red", "Green", "Blue" }, colour.Items);
                Assert.Equal("Green", colour.SelectedItem);
                Assert.False(colour.Enabled);
                Assert.True(colour.CalculateOnExit);

                surname.Text = "smith";
                Assert.Throws<ArgumentException>(() => surname.Text = "a much longer name");
                agree.IsChecked = false;
                colour.SelectedIndex = 2;
                Assert.Throws<ArgumentOutOfRangeException>(() => colour.SelectedIndex = 3);
                saved = document.ToBytes();
            }

            XElement root = SavedDocumentXml(saved);
            List<XElement> data = root.Descendants(w + "ffData").ToList();
            Assert.Equal("0", data[1].Element(w + "checkBox")!.Element(w + "checked")!.Attribute(w + "val")!.Value);
            Assert.Equal("2", data[2].Element(w + "ddList")!.Element(w + "result")!.Attribute(w + "val")!.Value);

            using WordDocument reloaded = WordDocument.Load(new MemoryStream(saved));
            Assert.Equal("SMITH", reloaded.FormFields[0].Text);
            Assert.False(reloaded.FormFields[1].IsChecked);
            Assert.Equal("Blue", reloaded.FormFields[2].SelectedItem);
        }

        [Fact]
        public void LegacyFormFieldsCreatedForAFormsProtectedDocumentRoundTrip() {
            XNamespace w = FormFieldW;
            byte[] saved;
            using (WordDocument document = WordDocument.Create()) {
                WordFormField name = document.AddParagraph("Name: ").AddFormField(WordFormFieldType.Text, "FullName");
                name.DefaultText = "Your name";
                name.MaxLength = 40;
                document.AddParagraph("Subscribe: ").AddFormField(WordFormFieldType.CheckBox, "Subscribe").DefaultChecked = true;
                WordFormField size = document.AddParagraph("Size: ").AddFormField(WordFormFieldType.DropDown, "Size");
                size.Items = new[] { "S", "M", "L" };
                size.DefaultIndex = 1;
                document.Settings.Protect(new WordProtectionOptions { Type = WordDocumentProtectionType.Forms });
                saved = document.ToBytes();
            }

            XElement root = SavedDocumentXml(saved);
            XElement textData = root.Descendants(w + "ffData").First();
            Assert.Equal("FullName", textData.Element(w + "name")!.Attribute(w + "val")!.Value);
            Assert.Equal("Your name", textData.Element(w + "textInput")!.Element(w + "default")!.Attribute(w + "val")!.Value);
            Assert.Equal(new[] { "FullName", "Subscribe", "Size" }, root.Descendants(w + "bookmarkStart").Select(start => start.Attribute(w + "name")!.Value));

            using (WordDocument reloaded = WordDocument.Load(new MemoryStream(saved))) {
                Assert.Empty(reloaded.ValidateDocument());
                Assert.Equal(WordDocumentProtectionType.Forms, reloaded.Settings.ProtectionType);
                IReadOnlyList<WordFormField> fields = reloaded.FormFields;
                Assert.Equal(3, fields.Count);
                Assert.Equal("Your name", fields[0].Text);
                Assert.Equal(40, fields[0].MaxLength);
                Assert.True(fields[1].IsChecked);
                Assert.Equal(new[] { "S", "M", "L" }, fields[2].Items);
                Assert.Equal("M", fields[2].SelectedItem);

                fields[0].Name = "Customer";
                fields[0].Text = "Ada";
                fields[2].Remove();
                saved = reloaded.ToBytes();
            }

            using WordDocument edited = WordDocument.Load(new MemoryStream(saved));
            Assert.Equal(new[] { "Customer", "Subscribe" }, edited.FormFields.Select(field => field.Name));
            Assert.Equal("Ada", edited.GetFormField("Customer")!.Text);
            Assert.Equal(new[] { "Customer", "Subscribe" }, edited.Bookmarks.Select(bookmark => bookmark.Name));
            Assert.DoesNotContain(SavedDocumentXml(saved).Descendants(w + "instrText"), instruction => instruction.Value.Contains("FORMDROPDOWN"));
        }
    }
}
