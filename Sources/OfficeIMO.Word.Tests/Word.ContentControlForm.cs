using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using W14 = DocumentFormat.OpenXml.Office2010.Word;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_ContentControlFormValuesFillAndExtractByTagOrAlias() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithContentControlFormValues.docx");
            string imagePath = Path.Combine(_directoryWithImages, "Kulek.jpg");
            string replacementImagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddStructuredDocumentTag("Contoso", "Client Alias", "ClientName");
                document.AddStructuredDocumentTag("Initial notes", "Notes Alias");
                document.AddParagraph("Accepted:").AddCheckBox(false, "Accepted Alias", "Accepted");
                document.AddParagraph("Due:").AddDatePicker(new DateTime(2026, 1, 1), "Due Alias", "DueDate");
                document.AddParagraph("Priority:").AddDropDownList(new[] { "Low", "Medium", "High" }, "Priority Alias", "Priority");
                document.AddParagraph("Contact:").AddComboBox(new[] { "Email", "Phone" }, "Contact Alias", "ContactMethod", defaultValue: "Email");
                document.AddParagraph("Logo:").AddPictureControl(imagePath, OfficeLength.Pixels(24), OfficeLength.Pixels(24), "Logo Alias", "Logo");
                document.AddParagraph("Items:").AddRepeatingSection("Items", "Items Alias", "Items");

                int updated = document.FillContentControlValues(new Dictionary<string, object?> {
                    ["ClientName"] = "Northwind",
                    ["Notes Alias"] = "Alias fallback notes",
                    ["Accepted"] = "yes",
                    ["DueDate"] = "2026-05-29",
                    ["Priority"] = "High",
                    ["ContactMethod"] = "Phone",
                    ["Logo"] = WordContentControlPictureValue.FromFile(replacementImagePath),
                    ["Items"] = new[] { "First", "Second", "Third" }
                });

                Assert.Equal(8, updated);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                IReadOnlyDictionary<string, object?> values = document.ExtractContentControlValues();

                Assert.Equal("Northwind", values["ClientName"]);
                Assert.Equal("Alias fallback notes", values["Notes Alias"]);
                Assert.Equal(true, values["Accepted"]);
                Assert.Equal(new DateTime(2026, 5, 29), ((DateTime?)values["DueDate"])!.Value.Date);
                Assert.Equal("High", values["Priority"]);
                Assert.Equal("Phone", values["ContactMethod"]);
                var logo = Assert.IsType<WordContentControlPictureValue>(values["Logo"]);
                Assert.Equal("EvotecLogo.png", logo.FileName);
                Assert.Equal(File.ReadAllBytes(replacementImagePath), logo.Bytes);
                var items = Assert.IsAssignableFrom<IReadOnlyList<string>>(values["Items"]);
                Assert.Equal(new[] { "First", "Second", "Third" }, items);
                Assert.DoesNotContain("Accepted Alias", values.Keys);
                Assert.DoesNotContain("Due Alias", values.Keys);
                Assert.DoesNotContain("Priority Alias", values.Keys);
                Assert.DoesNotContain("Contact Alias", values.Keys);
                Assert.DoesNotContain("Logo Alias", values.Keys);
                Assert.DoesNotContain("Items Alias", values.Keys);

                Assert.Equal("Northwind", document.GetContentControl<WordStructuredDocumentTag>("ClientName", WordContentControlFormKey.Tag)!.Text);
                Assert.True(document.GetContentControl<WordCheckBox>("Accepted", WordContentControlFormKey.Tag)!.IsChecked);
                Assert.Equal(new DateTime(2026, 5, 29), document.GetContentControl<WordDatePicker>("DueDate", WordContentControlFormKey.Tag)!.Date!.Value.Date);
                Assert.Equal("High", document.GetContentControl<WordDropDownList>("Priority", WordContentControlFormKey.Tag)!.SelectedValue);
                Assert.Equal("Phone", document.GetContentControl<WordComboBox>("ContactMethod", WordContentControlFormKey.Tag)!.SelectedValue);
                Assert.NotNull(document.GetContentControl<WordPictureControl>("Logo", WordContentControlFormKey.Tag)!.Image);
                Assert.Equal(new[] { "First", "Second", "Third" }, document.GetContentControl<WordRepeatingSection>("Items", WordContentControlFormKey.Tag)!.TextItems);
            }

            using (WordprocessingDocument wordDocument = WordprocessingDocument.Open(filePath, false)) {
                var textValues = wordDocument.MainDocumentPart!.Document.Body!.Descendants<SdtRun>()
                    .SelectMany(sdt => sdt.SdtContentRun?.Descendants<Text>() ?? Enumerable.Empty<Text>())
                    .Select(text => text.Text)
                    .ToArray();

                Assert.Contains("2026-05-29", textValues);
                Assert.Contains("High", textValues);
                Assert.Contains("Phone", textValues);

                // Word writes each item as a content control whose properties carry
                // w15:repeatingSectionItem; the item text lives in that control.
                var repeatingItems = wordDocument.MainDocumentPart!.Document.Body!.Descendants<SdtBlock>()
                    .Where(sdt => sdt.SdtProperties?.Elements<DocumentFormat.OpenXml.Office2013.Word.SdtRepeatedSectionItem>().Any() == true)
                    .ToList();
                Assert.True(repeatingItems.Count >= 3);
                Assert.Contains(repeatingItems, item => item.InnerText.Contains("First"));
                Assert.Contains(repeatingItems, item => item.InnerText.Contains("Second"));
                Assert.Contains(repeatingItems, item => item.InnerText.Contains("Third"));
            }
        }

        [Fact]
        public void Test_ContentControlForm_WordAuthoredFixtureCanValidateFillAndExtractValues() {
            string filePath = CopyFixtureDoc(Path.Combine("Word", "PremiumGaps", "TemplateMailMerge", "word-authored-content-control-form.docx"));
            string replacementImagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");

            using (WordDocument document = WordDocument.Load(filePath)) {
                WordContentControlFormValidationResult validation = document.ValidateContentControlValues(new Dictionary<string, object?> {
                    ["ClientName"] = "Northwind Traders",
                    ["Accepted"] = true,
                    ["DueDate"] = new DateTime(2026, 7, 15),
                    ["Priority"] = "High",
                    ["ContactMethod"] = "Teams",
                    ["Notes"] = "Imported rich-text notes",
                    ["Logo"] = WordContentControlPictureValue.FromFile(replacementImagePath),
                    ["ReferenceCode"] = "REF-2026-001"
                });

                Assert.True(validation.IsValid, string.Join(Environment.NewLine, validation.Issues.Select(issue => issue.Message)));
                Assert.Equal(new[] { "Accepted", "ClientName", "ContactMethod", "DueDate", "Logo", "Notes", "Priority", "ReferenceCode" }, validation.ExpectedKeys);
                Assert.Contains("\"expectedKeyCount\": 8", validation.ToJson(), StringComparison.Ordinal);
                Assert.Contains("- ReferenceCode", validation.ToMarkdown(), StringComparison.Ordinal);

                int updated = document.FillContentControlValues(new Dictionary<string, object?> {
                    ["ClientName"] = "Northwind Traders",
                    ["Accepted"] = true,
                    ["DueDate"] = new DateTime(2026, 7, 15),
                    ["Priority"] = "High",
                    ["ContactMethod"] = "Teams",
                    ["Notes"] = "Imported rich-text notes",
                    ["Logo"] = WordContentControlPictureValue.FromFile(replacementImagePath),
                    ["ReferenceCode"] = "REF-2026-001"
                });

                Assert.Equal(8, updated);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                IReadOnlyDictionary<string, object?> values = document.ExtractContentControlValues();

                Assert.Equal("Northwind Traders", values["ClientName"]);
                Assert.Equal(true, values["Accepted"]);
                Assert.Equal(new DateTime(2026, 7, 15), ((DateTime?)values["DueDate"])!.Value.Date);
                Assert.Equal("High", values["Priority"]);
                Assert.Equal("Teams", values["ContactMethod"]);
                Assert.Equal("Imported rich-text notes", values["Notes"]);
                var logo = Assert.IsType<WordContentControlPictureValue>(values["Logo"]);
                Assert.Equal("EvotecLogo.png", logo.FileName);
                Assert.Equal(File.ReadAllBytes(replacementImagePath), logo.Bytes);
                Assert.Equal("REF-2026-001", values["ReferenceCode"]);
                Assert.True(document.GetContentControl<WordCheckBox>("Accepted", WordContentControlFormKey.Tag)!.IsChecked);
                Assert.Equal("High", document.GetContentControl<WordDropDownList>("Priority", WordContentControlFormKey.Tag)!.SelectedValue);
                Assert.Equal("Teams", document.GetContentControl<WordComboBox>("ContactMethod", WordContentControlFormKey.Tag)!.SelectedValue);
                Assert.Equal("Imported rich-text notes", document.GetContentControl<WordStructuredDocumentTag>("Notes", WordContentControlFormKey.Tag)!.Text);
                Assert.Equal(File.ReadAllBytes(replacementImagePath), document.GetContentControl<WordPictureControl>("Logo", WordContentControlFormKey.Tag)!.Image!.ToBytes());
                Assert.Equal("REF-2026-001", document.GetContentControl<WordStructuredDocumentTag>("ReferenceCode", WordContentControlFormKey.Tag)!.Text);
            }

            using (WordprocessingDocument wordDocument = WordprocessingDocument.Open(filePath, false)) {
                var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                var errors = validator.Validate(wordDocument).ToList();
                Assert.True(errors.Count == 0, FormatValidationErrors(errors));
            }
        }

        [Fact]
        public void Test_ContentControlFormValidationAcceptsListItemValues() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithContentControlFormListItemValues.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                WordDropDownList country = document.AddParagraph("Country:").AddDropDownList(new[] { "United States" }, "Country Alias", "Country");
                WordNodeXml.Edit<SdtRun>(document, country.Node, control => {
                    ListItem countryItem = control.SdtProperties!.GetFirstChild<SdtContentDropDownList>()!.Elements<ListItem>().Single();
                    countryItem.Value = "US";
                    countryItem.DisplayText = "United States";
                });

                WordComboBox status = document.AddParagraph("Status:").AddComboBox(new[] { "In progress" }, "Status Alias", "Status", defaultValue: "In progress");
                WordNodeXml.Edit<SdtRun>(document, status.Node, control => {
                    ListItem statusItem = control.SdtProperties!.GetFirstChild<SdtContentComboBox>()!.Elements<ListItem>().Single();
                    statusItem.Value = "IP";
                    statusItem.DisplayText = "In progress";
                });

                WordContentControlFormValidationResult validation = document.ValidateContentControlValues(new Dictionary<string, object?> {
                    ["Country"] = "US",
                    ["Status"] = "IP"
                });

                Assert.True(validation.IsValid, validation.ToJson());
                int updated = document.FillContentControlValues(new Dictionary<string, object?> {
                    ["Country"] = "US",
                    ["Status"] = "IP"
                });

                Assert.Equal(2, updated);
                Assert.Equal("US", country.SelectedValue);
                Assert.Equal("IP", status.SelectedValue);
            }
        }

        [Fact]
        public void Test_ContentControlFormValidationReportsMissingInvalidAndUnusedValues() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithContentControlFormValidation.docx");
            string imagePath = Path.Combine(_directoryWithImages, "Kulek.jpg");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddStructuredDocumentTag("Contoso", "Client Alias", "ClientName");
                document.AddParagraph("Accepted:").AddCheckBox(false, "Accepted Alias", "Accepted");
                document.AddParagraph("Due:").AddDatePicker(new DateTime(2026, 1, 1), "Due Alias", "DueDate");
                document.AddParagraph("Priority:").AddDropDownList(new[] { "Low", "Medium", "High" }, "Priority Alias", "Priority");
                document.AddParagraph("Contact:").AddComboBox(new[] { "Email", "Phone" }, "Contact Alias", "ContactMethod", defaultValue: "Email");
                document.AddParagraph("Logo:").AddPictureControl(imagePath, OfficeLength.Pixels(24), OfficeLength.Pixels(24), "Logo Alias", "Logo");
                document.AddParagraph("Items:").AddRepeatingSection("Items", "Items Alias", "Items");

                WordContentControlFormValidationResult valid = document.ValidateContentControlValues(new Dictionary<string, object?> {
                    ["clientname"] = "Northwind",
                    ["Accepted"] = true,
                    ["DueDate"] = new DateTime(2026, 5, 29),
                    ["Priority"] = "Medium",
                    ["ContactMethod"] = "Phone",
                    ["Logo"] = WordContentControlPictureValue.FromFile(imagePath),
                    ["Items"] = new[] { "One", "Two" }
                });

                Assert.True(valid.IsValid, string.Join(Environment.NewLine, valid.Issues.Select(issue => issue.Message)));
                Assert.Equal(new[] { "Accepted", "ClientName", "ContactMethod", "DueDate", "Items", "Logo", "Priority" }, valid.ExpectedKeys);
                Assert.Same(valid, valid.EnsureValid());

                WordContentControlFormValidationResult invalid = document.ValidateContentControlValues(new Dictionary<string, object?> {
                    ["ClientName"] = "Northwind",
                    ["Accepted"] = "not-a-bool",
                    ["DueDate"] = "not-a-date",
                    ["Priority"] = "Urgent",
                    ["Logo"] = WordContentControlPictureValue.FromFile(Path.Combine(_directoryWithImages, "missing-logo.png")),
                    ["Items"] = 12345,
                    ["Extra"] = "Ignored"
                });

                Assert.False(invalid.IsValid);
                Assert.Contains(invalid.Issues, issue => issue.Kind == WordContentControlFormIssueKind.InvalidBoolean && issue.Key == "Accepted");
                Assert.Contains(invalid.Issues, issue => issue.Kind == WordContentControlFormIssueKind.InvalidDate && issue.Key == "DueDate");
                Assert.Contains(invalid.Issues, issue => issue.Kind == WordContentControlFormIssueKind.InvalidChoice && issue.Key == "Priority");
                Assert.Contains(invalid.Issues, issue => issue.Kind == WordContentControlFormIssueKind.InvalidImage && issue.Key == "Logo");
                Assert.Contains(invalid.Issues, issue => issue.Kind == WordContentControlFormIssueKind.InvalidRepeatingSection && issue.Key == "Items");
                Assert.Contains(invalid.Issues, issue => issue.Kind == WordContentControlFormIssueKind.MissingValue && issue.Key == "ContactMethod");
                Assert.Contains(invalid.Issues, issue => issue.Kind == WordContentControlFormIssueKind.UnusedValue && issue.Key == "Extra");
                Assert.Throws<InvalidOperationException>(() => invalid.EnsureValid());

                // A computed number selects the numeric choice it equals at 15 significant digits, on every framework.
                document.AddParagraph("Rate:").AddDropDownList(new[] { "0.3", "0.5" }, "Rate Alias", "Rate");
                var rate = new Dictionary<string, object?> { ["Rate"] = 0.1 + 0.2 };
                Assert.DoesNotContain(document.ValidateContentControlValues(rate).Issues,
                    issue => issue.Kind == WordContentControlFormIssueKind.InvalidChoice && issue.Key == "Rate");
                Assert.Contains(document.ValidateContentControlValues(new Dictionary<string, object?> { ["Rate"] = 0.4 }).Issues,
                    issue => issue.Kind == WordContentControlFormIssueKind.InvalidChoice && issue.Key == "Rate");
                Assert.Equal(1, document.FillContentControlValues(rate));
                Assert.Equal("0.3", document.DropDownLists.Single(list => list.Tag == "Rate").SelectedValue);

                // Exactly halfway at the 16th digit, the even neighbour is selected on every framework.
                document.AddParagraph("Amount:").AddDropDownList(new[] { "100000000000001", "100000000000000" }, "Amount Alias", "Amount");
                Assert.Equal(1, document.FillContentControlValues(new Dictionary<string, object?> { ["Amount"] = 100000000000000.5 }));
                Assert.Equal("100000000000000", document.DropDownLists.Single(list => list.Tag == "Amount").SelectedValue);

                string json = invalid.ToJson();
                using JsonDocument parsed = JsonDocument.Parse(json);
                JsonElement root = parsed.RootElement;
                Assert.False(root.GetProperty("isValid").GetBoolean());
                Assert.Equal(7, root.GetProperty("expectedKeyCount").GetInt32());
                Assert.Equal(7, root.GetProperty("suppliedKeyCount").GetInt32());
                Assert.Equal(invalid.Issues.Count, root.GetProperty("issueCount").GetInt32());
                Assert.Contains(root.GetProperty("expectedKeys").EnumerateArray(), key => key.GetString() == "ContactMethod");
                Assert.Contains(root.GetProperty("issues").EnumerateArray(), issue =>
                    issue.GetProperty("kind").GetString() == nameof(WordContentControlFormIssueKind.MissingValue) &&
                    issue.GetProperty("key").GetString() == "ContactMethod" &&
                    issue.GetProperty("controlType").GetString() == "Combo box");

                string markdown = invalid.ToMarkdown();
                Assert.Contains("# Content-Control Form Validation", markdown);
                Assert.Contains("| Valid | no |", markdown);
                Assert.Contains("## Expected Keys", markdown);
                Assert.Contains("- ContactMethod", markdown);
                Assert.Contains("| MissingValue | ContactMethod | Combo box |", markdown);
            }
        }

        [Fact]
        public void Test_ContentControlFormValidationUsesPicturePayloadForFilesAndBytes() {
            string originalImagePath = Path.Combine(_directoryWithImages, "Kulek.jpg");
            byte[] invalidBytes = { 1, 2, 3, 4 };
            string invalidImagePath = Path.GetTempFileName();

            try {
                File.WriteAllBytes(invalidImagePath, invalidBytes);
                using WordDocument document = WordDocument.Create();
                document.AddParagraph().AddPictureControl(originalImagePath, OfficeLength.Pixels(24), OfficeLength.Pixels(24), tag: "Logo");

                foreach (WordContentControlPictureValue value in new[] {
                    WordContentControlPictureValue.FromBytes(invalidBytes, "not-an-image.jpg"),
                    WordContentControlPictureValue.FromFile(invalidImagePath)
                }) {
                    var values = new Dictionary<string, object?> { ["Logo"] = value };
                    WordContentControlFormValidationResult result = document.ValidateContentControlValues(values);
                    Assert.False(result.IsValid);
                    WordContentControlFormIssue issue = Assert.Single(result.Issues);
                    Assert.Equal(WordContentControlFormIssueKind.InvalidImage, issue.Kind);
                    Assert.Equal("Logo", issue.Key);
                }

                byte[] originalBytes = File.ReadAllBytes(originalImagePath);
                var validValues = new Dictionary<string, object?> {
                    ["Logo"] = WordContentControlPictureValue.FromBytes(originalBytes, "replacement")
                };
                Assert.True(document.ValidateContentControlValues(validValues).IsValid);
                Assert.Equal(1, document.FillContentControlValues(validValues));
                Assert.Equal(originalBytes, document.GetContentControl<WordPictureControl>("Logo", WordContentControlFormKey.Tag)!.Image!.ToBytes());
            } finally {
                File.Delete(invalidImagePath);
            }
        }

        [Fact]
        public void Test_ContentControlFormPictureValuesDoNotReadRawStringPaths() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithRawPathPictureFormValue.docx");
            string originalImagePath = Path.Combine(_directoryWithImages, "Kulek.jpg");
            string replacementImagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            byte[] originalBytes;

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Logo:").AddPictureControl(originalImagePath, OfficeLength.Pixels(24), OfficeLength.Pixels(24), "Logo Alias", "Logo");
                originalBytes = document.GetContentControl<WordPictureControl>("Logo", WordContentControlFormKey.Tag)!.Image!.ToBytes();

                WordContentControlFormValidationResult validation = document.ValidateContentControlValues(new Dictionary<string, object?> {
                    ["Logo"] = replacementImagePath
                });

                Assert.False(validation.IsValid);
                Assert.Contains(validation.Issues, issue => issue.Kind == WordContentControlFormIssueKind.InvalidImage && issue.Key == "Logo");

                int updated = document.FillContentControlValues(new Dictionary<string, object?> {
                    ["Logo"] = replacementImagePath
                });

                Assert.Equal(0, updated);
                Assert.Equal(originalBytes, document.GetContentControl<WordPictureControl>("Logo", WordContentControlFormKey.Tag)!.Image!.ToBytes());

                int trustedUpdated = document.FillContentControlValues(new Dictionary<string, object?> {
                    ["Logo"] = WordContentControlPictureValue.FromFile(replacementImagePath)
                });

                Assert.Equal(1, trustedUpdated);
                Assert.Equal(File.ReadAllBytes(replacementImagePath), document.GetContentControl<WordPictureControl>("Logo", WordContentControlFormKey.Tag)!.Image!.ToBytes());
            }
        }

        [Fact]
        public void Test_ContentControlFormValidationReportsAmbiguousTagAliasKeys() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithAmbiguousContentControlFormKeys.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddStructuredDocumentTag("Contoso", "Shared Alias", "ClientName");
                document.AddStructuredDocumentTag("Migration", "Shared Alias", "ProjectName");

                WordContentControlFormValidationResult result = document.ValidateContentControlValues(new Dictionary<string, object?> {
                    ["ClientName"] = "Northwind",
                    ["ProjectName"] = "Website refresh"
                });

                WordContentControlFormIssue duplicate = Assert.Single(result.Issues, issue => issue.Kind == WordContentControlFormIssueKind.DuplicateKey);
                Assert.Equal("Shared Alias", duplicate.Key);
                Assert.Contains("multiple content controls", duplicate.Message, StringComparison.OrdinalIgnoreCase);
                Assert.Throws<InvalidOperationException>(() => result.EnsureValid());
            }
        }

        [Fact]
        public void Test_ContentControlFormPlainControlsRemainBindableWhenKeysOverlapSpecializedControls() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithOverlappingSpecializedAndPlainContentControlKeys.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Accepted:").AddCheckBox(false, "Shared", "Accepted");
                WordStructuredDocumentTag plain = document.AddParagraph("Plain:").AddStructuredDocumentTag("Original", "Shared", "PlainShared");

                WordContentControlFormValidationResult validation = document.ValidateContentControlValues(
                    new Dictionary<string, object?> {
                        ["Shared"] = true
                    },
                    WordContentControlFormKey.Alias);

                Assert.Contains(validation.Issues, issue =>
                    issue.Kind == WordContentControlFormIssueKind.DuplicateKey &&
                    issue.Key == "Shared");

                int updated = document.FillContentControlValues(
                    new Dictionary<string, object?> {
                        ["Shared"] = "Plain value"
                    },
                    WordContentControlFormKey.Alias);

                Assert.Equal(1, updated);
                Assert.False(document.GetContentControl<WordCheckBox>("Accepted", WordContentControlFormKey.Tag)!.IsChecked);
                Assert.Equal("Plain value", plain.Text);
            }
        }

        [Fact]
        public void Test_ContentControlForm_TableScopedCheckBoxesRetainBooleanValues() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithTableScopedSpecializedContentControl.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                var checkBox = new W14.SdtContentCheckBox();
                var table = new Table(
                    new TableRow(
                        new TableCell(
                            new Paragraph(
                                new SdtRun(
                                    new SdtProperties(
                                        new SdtAlias { Val = "Table Accepted" },
                                        new Tag { Val = "TableAccepted" },
                                        checkBox),
                                    new SdtContentRun(
                                        new Run(new Text("Unchecked") { Space = SpaceProcessingModeValues.Preserve })))))));
                WordPartXml.EditBody(document, body => body.Append(table));
                // Reads return copies, so read the table back from the document after each change.
                Table TableXml() => WordPartXml.Body(document).Elements<Table>().Single();

                var invalidValues = new Dictionary<string, object?> {
                    ["TableAccepted"] = "Approved"
                };
                WordContentControlFormIssue issue = Assert.Single(document.ValidateContentControlValues(invalidValues).Issues);
                Assert.Equal(WordContentControlFormIssueKind.InvalidBoolean, issue.Kind);
                Assert.Equal("TableAccepted", issue.Key);
                Assert.Equal(0, document.FillContentControlValues(invalidValues));
                Assert.Equal("Unchecked", Assert.Single(TableXml().Descendants<Text>()).Text);

                WordContentControlFormValidationResult validation = document.ValidateContentControlValues(new Dictionary<string, object?> {
                    ["TableAccepted"] = true
                });
                Assert.True(validation.IsValid, string.Join(Environment.NewLine, validation.Issues.Select(item => item.Message)));

                int updated = document.FillContentControlValues(new Dictionary<string, object?> {
                    ["TableAccepted"] = true
                });

                Assert.Equal(1, updated);
                IReadOnlyDictionary<string, object?> values = document.ExtractContentControlValues();
                Assert.True(Assert.IsType<bool>(values["TableAccepted"]));
                Assert.Equal(W14.OnOffValues.One, TableXml().Descendants<W14.SdtContentCheckBox>().Single().GetFirstChild<W14.Checked>()!.Val!.Value);
                Assert.Equal("☑", Assert.Single(TableXml().Descendants<Text>()).Text);
            }
        }

        [Fact]
        public void Test_ContentControlFormValidationReportsUnmappedPlainControls() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithUnmappedPlainContentControl.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                WordPartXml.EditBody(document, body => body.Append(new SdtBlock(
                    new SdtProperties(),
                    new SdtContentBlock(
                        new Paragraph(
                            new Run(
                                new Text("Unmapped plain control") { Space = SpaceProcessingModeValues.Preserve }))))));

                WordContentControlFormValidationResult validation = document.ValidateContentControlValues(
                    new Dictionary<string, object?>(),
                    requireAllControls: true);

                WordContentControlFormIssue issue = Assert.Single(validation.Issues, item => item.Kind == WordContentControlFormIssueKind.UnmappedControl);
                Assert.Equal("Structured document tag", issue.ControlType);
                Assert.False(validation.IsValid);
            }
        }

        [Fact]
        public void Test_ContentControlFormValidationJsonEscapesControlCharacters() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithControlCharacterFormKeys.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddStructuredDocumentTag("Contoso", "Client", "ClientName");

                WordContentControlFormValidationResult result = document.ValidateContentControlValues(new Dictionary<string, object?> {
                    ["Bad\u0001Key"] = "Northwind"
                });

                string json = result.ToJson();

                Assert.Contains("Bad\\u0001Key", json, StringComparison.Ordinal);
                using JsonDocument parsed = JsonDocument.Parse(json);
                Assert.Equal("Bad\u0001Key", parsed.RootElement.GetProperty("suppliedKeys")[0].GetString());
            }
        }
    }
}
