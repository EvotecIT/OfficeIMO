using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_MailMerge_PreflightTemplateReportsCapabilitiesAndSerializes() {
            string filePath = Path.Combine(_directoryWithFiles, "MailMergePreflightClean.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Hello ")
                    .AddField(WordFieldType.MergeField, parameters: new List<string> { "\"Name\"" });
                document.AddParagraph("{{#ShowDiscount}}");
                document.AddParagraph("Discount: ")
                    .AddField(WordFieldType.MergeField, parameters: new List<string> { "\"Discount\"" });
                document.AddParagraph("{{/ShowDiscount}}");
                document.AddParagraph("{{#each Lines}}");
                document.AddParagraph("Line ")
                    .AddField(WordFieldType.MergeField, parameters: new List<string> { "\"LineName\"" });
                document.AddParagraph("{{/each Lines}}");

                WordTemplatePreflightReport report = WordMailMerge.PreflightTemplate(
                    document,
                    mergeFieldNames: new[] { "Name", "Discount", "LineName" },
                    conditionNames: new[] { "ShowDiscount" },
                    repeatingBlockNames: new[] { "Lines" });

                Assert.True(report.CanBindTemplate);
                Assert.True(report.Can(WordTemplatePreflightCapability.BindMergeFields));
                Assert.True(report.Can(WordTemplatePreflightCapability.BindConditionalBlocks));
                Assert.True(report.Can(WordTemplatePreflightCapability.BindRepeatingBlocks));
                Assert.Same(report, report.EnsureCan(WordTemplatePreflightCapability.BindTemplate));
                Assert.Equal(3, report.MergeFieldCount);
                Assert.Equal(1, report.ConditionalBlockCount);
                Assert.Equal(1, report.RepeatingBlockCount);
                Assert.Equal(0, report.IssueCount);

                string json = report.ToJson();
                Assert.Contains("\"canBindTemplate\": true", json);
                Assert.Contains("\"mergeFieldNames\": [\"Discount\", \"LineName\", \"Name\"]", json);

                string markdown = report.ToMarkdown();
                Assert.Contains("# Word Template Preflight Report", markdown);
                Assert.Contains("| Can bind template | yes |", markdown);
            }
        }

        [Fact]
        public void Test_MailMerge_PreflightTemplateSeparatesCapabilityDiagnostics() {
            string filePath = Path.Combine(_directoryWithFiles, "MailMergePreflightBlocked.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Hello ")
                    .AddField(WordFieldType.MergeField, parameters: new List<string> { "\"Name\"" });
                document.AddParagraph("{{#ShowDiscount}}");
                document.AddParagraph("{{#each Lines}}");
                document.AddParagraph("Line");

                WordTemplatePreflightReport report = WordMailMerge.PreflightTemplate(
                    document,
                    mergeFieldNames: new string[0],
                    conditionNames: new string[0],
                    repeatingBlockNames: new string[0]);

                Assert.False(report.CanBindTemplate);
                Assert.False(report.Can(WordTemplatePreflightCapability.BindMergeFields));
                Assert.False(report.Can(WordTemplatePreflightCapability.BindConditionalBlocks));
                Assert.False(report.Can(WordTemplatePreflightCapability.BindRepeatingBlocks));

                Assert.Contains(report.GetDiagnostics(WordTemplatePreflightCapability.BindMergeFields), issue =>
                    issue.Kind == WordMailMergeTemplateIssueKind.MissingMergeFieldValue && issue.Name == "Name");
                Assert.Contains(report.GetDiagnostics(WordTemplatePreflightCapability.BindConditionalBlocks), issue =>
                    issue.Kind == WordMailMergeTemplateIssueKind.UnmatchedConditionalStart && issue.Name == "ShowDiscount");
                Assert.Contains(report.GetDiagnostics(WordTemplatePreflightCapability.BindRepeatingBlocks), issue =>
                    issue.Kind == WordMailMergeTemplateIssueKind.UnmatchedRepeatingBlockStart && issue.Name == "Lines");

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                    report.EnsureCan(WordTemplatePreflightCapability.BindMergeFields));
                Assert.Contains("Merge field 'Name' was not supplied.", exception.Message);

                string markdown = report.ToMarkdown();
                Assert.Contains("MissingMergeFieldValue", markdown);
                Assert.Contains("UnmatchedConditionalStart", markdown);
                Assert.Contains("UnmatchedRepeatingBlockStart", markdown);
            }
        }

        [Fact]
        public void Test_MailMerge_PreflightRejectsFormattingOutsideExecutionProfile() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().Edit(p => p.Append(new SimpleField(new Run(new Text("placeholder"))) {
                Instruction = " MERGEFIELD Name \\b \"Dear \" "
            }));

            WordTemplatePreflightReport preflight = WordMailMerge.PreflightTemplate(
                document,
                mergeFieldNames: new[] { "Name" });
            WordMailMergeExecutionReport execution = WordMailMerge.ExecuteWithReport(
                document,
                new Dictionary<string, string> { ["Name"] = "Ada" });

            Assert.False(preflight.CanBindTemplate);
            Assert.False(preflight.Can(WordTemplatePreflightCapability.BindMergeFields));
            Assert.Contains(preflight.Issues, issue =>
                issue.Kind == WordMailMergeTemplateIssueKind.UnsupportedMergeFieldFormatting &&
                issue.Name == "Name" &&
                issue.Message.Contains("\\b", StringComparison.Ordinal));
            Assert.Equal(WordMailMergeFieldStatus.UnsupportedFormatting, Assert.Single(execution.Fields).Status);
        }

        [Fact]
        public void Test_MailMerge_PreflightRejectsConflictingPictureSwitches() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().Edit(p => p.Append(new SimpleField(new Run(new Text("placeholder"))) {
                Instruction = " MERGEFIELD Value \\# \"0.00\" \\@ \"yyyy\" "
            }));

            WordTemplatePreflightReport preflight = WordMailMerge.PreflightTemplate(
                document,
                mergeFieldNames: new[] { "Value" });
            WordMailMergeExecutionReport execution = WordMailMerge.ExecuteWithReport(
                document,
                new Dictionary<string, string> { ["Value"] = "123.45" });

            Assert.False(preflight.CanBindTemplate);
            Assert.Contains(preflight.Issues, issue =>
                issue.Kind == WordMailMergeTemplateIssueKind.UnsupportedMergeFieldFormatting &&
                issue.Name == "Value" &&
                issue.Message.Contains("cannot combine", StringComparison.Ordinal));
            Assert.Equal(WordMailMergeFieldStatus.UnsupportedFormatting, Assert.Single(execution.Fields).Status);
            Assert.Single(WordPartXml.Body(document).Descendants<SimpleField>());
        }

        [Fact]
        public void Test_MailMerge_PreflightRejectsExplicitlyEmptyDatePicture() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().Edit(p => p.Append(new SimpleField(new Run(new Text("placeholder"))) {
                Instruction = " MERGEFIELD EventTime \\@ \"\" "
            }));

            WordTemplatePreflightReport preflight = WordMailMerge.PreflightTemplate(
                document,
                mergeFieldNames: new[] { "EventTime" });
            WordMailMergeExecutionReport execution = WordMailMerge.ExecuteWithReport(
                document,
                new Dictionary<string, string> { ["EventTime"] = "2026-08-01T10:00:00Z" });

            Assert.False(preflight.CanBindTemplate);
            Assert.Contains(preflight.Issues, issue =>
                issue.Kind == WordMailMergeTemplateIssueKind.UnsupportedMergeFieldFormatting &&
                issue.Name == "EventTime" &&
                issue.Message.Contains("empty picture", StringComparison.OrdinalIgnoreCase));
            Assert.Equal(WordMailMergeFieldStatus.UnsupportedFormatting, Assert.Single(execution.Fields).Status);
            Assert.Single(WordPartXml.Body(document).Descendants<SimpleField>());
        }

        [Fact]
        public void Test_MailMerge_PreflightRejectsUnsupportedNonzeroNumericPictureSection() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().Edit(p => p.Append(new SimpleField(new Run(new Text("placeholder"))) {
                Instruction = " MERGEFIELD Value \\# \"0;*\" "
            }));

            WordTemplatePreflightReport preflight = WordMailMerge.PreflightTemplate(
                document,
                mergeFieldNames: new[] { "Value" });
            WordMailMergeExecutionReport execution = WordMailMerge.ExecuteWithReport(
                document,
                new Dictionary<string, string> { ["Value"] = "-1" });

            Assert.False(preflight.CanBindTemplate);
            Assert.Contains(preflight.Issues, issue =>
                issue.Kind == WordMailMergeTemplateIssueKind.UnsupportedMergeFieldFormatting &&
                issue.Name == "Value" &&
                issue.Message.Contains("dangling fill", StringComparison.OrdinalIgnoreCase));
            Assert.Equal(WordMailMergeFieldStatus.UnsupportedFormatting, Assert.Single(execution.Fields).Status);
            Assert.Single(WordPartXml.Body(document).Descendants<SimpleField>());
        }

        [Fact]
        public void Test_MailMerge_PreflightKeepsOuterFieldSeparateFromNestedTextBoxParagraph() {
            using WordDocument document = WordDocument.Create();
            WordParagraph outerParagraph = document.AddParagraph();
            WordTextBox textBox = outerParagraph.AddTextBoxVml("nested placeholder");
            WordNodeXml.Edit<TextBoxContent>(document, textBox.BoxContentNode, content => {
                Paragraph nestedParagraph = content.Descendants<Paragraph>().Single();
                nestedParagraph.RemoveAllChildren();
                nestedParagraph.Append(
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(" MERGEFIELD Inner ")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                    new Run(new Text("inner placeholder")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            });

            outerParagraph.Edit(p => {
                Run textBoxRun = p.Elements<Run>().Single();
                p.InsertBefore(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }), textBoxRun);
                p.InsertBefore(new Run(new FieldCode(" MERGEFIELD Outer ")), textBoxRun);
                p.InsertBefore(new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }), textBoxRun);
                p.InsertAfter(new Run(new FieldChar { FieldCharType = FieldCharValues.End }), textBoxRun);
            });

            WordMailMergeTemplateInspection inspection = WordMailMerge.InspectTemplate(
                document,
                mergeFieldNames: new[] { "Inner" });
            WordTemplatePreflightReport preflight = WordMailMerge.PreflightTemplate(
                document,
                mergeFieldNames: new[] { "Inner" });

            Assert.Equal(new[] { "Inner", "Outer" }, inspection.MergeFieldNames);
            Assert.Contains(inspection.Issues, issue =>
                issue.Kind == WordMailMergeTemplateIssueKind.MissingMergeFieldValue &&
                issue.Name == "Outer");
            Assert.Equal(2, preflight.MergeFieldCount);
            Assert.False(preflight.CanBindTemplate);
        }

        [Fact]
        public void Test_MailMerge_PreflightReadsComplexInstructionFromBeginRun() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().Edit(p => p.Append(
                new Run(
                    new FieldChar { FieldCharType = FieldCharValues.Begin },
                    new FieldCode(" MERGEFIELD SameRun ")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("placeholder")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End })));

            WordMailMergeTemplateInspection inspection = WordMailMerge.InspectTemplate(
                document,
                mergeFieldNames: Array.Empty<string>());
            WordTemplatePreflightReport preflight = WordMailMerge.PreflightTemplate(
                document,
                mergeFieldNames: Array.Empty<string>());
            WordMailMergeExecutionReport execution = WordMailMerge.ExecuteWithReport(
                document,
                new Dictionary<string, string>());

            Assert.Equal(new[] { "SameRun" }, inspection.MergeFieldNames);
            Assert.Contains(inspection.Issues, issue =>
                issue.Kind == WordMailMergeTemplateIssueKind.MissingMergeFieldValue &&
                issue.Name == "SameRun");
            Assert.False(preflight.CanBindTemplate);
            Assert.Equal(WordMailMergeFieldStatus.MissingValue, Assert.Single(execution.Fields).Status);
        }

        [Fact]
        public void Test_MailMerge_PreflightKeepsOuterFieldsAroundNestedInlineContentControls() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().Edit(p => p.Append(
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" NEXTIF \"Status\" = \"Active\" ")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                CreatePreflightInlineComplexField(" MERGEFIELD InnerControl "),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End })));
            document.AddParagraph().Edit(p => p.Append(
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" MERGEFIELD Outer ")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                CreatePreflightInlineComplexField(" MERGEFIELD InnerMerge "),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End })));

            WordMailMergeTemplateInspection inspection = WordMailMerge.InspectTemplate(
                document,
                mergeFieldNames: new[] { "InnerControl", "InnerMerge" });
            WordTemplatePreflightReport preflight = WordMailMerge.PreflightTemplate(
                document,
                mergeFieldNames: new[] { "InnerControl", "InnerMerge" });
            WordTemplatePreflightReport fullySupplied = WordMailMerge.PreflightTemplate(
                document,
                mergeFieldNames: new[] { "InnerControl", "InnerMerge", "Outer" });

            Assert.Equal(new[] { "InnerControl", "InnerMerge", "Outer" }, inspection.MergeFieldNames);
            Assert.Contains(inspection.Issues, issue =>
                issue.Kind == WordMailMergeTemplateIssueKind.UnsupportedMailMergeControlField &&
                issue.Name == "NEXTIF");
            Assert.Contains(inspection.Issues, issue =>
                issue.Kind == WordMailMergeTemplateIssueKind.MissingMergeFieldValue &&
                issue.Name == "Outer");
            Assert.False(preflight.CanBindTemplate);
            Assert.Contains(fullySupplied.Issues, issue =>
                issue.Kind == WordMailMergeTemplateIssueKind.MalformedMergeField);
            Assert.False(fullySupplied.Can(WordTemplatePreflightCapability.BindMergeFields));
            Assert.False(fullySupplied.CanBindTemplate);
        }

        [Fact]
        public void Test_MailMerge_PreflightTemplateSeesTableCellTemplateMarkersAfterSaveLoad() {
            string filePath = Path.Combine(_directoryWithFiles, "MailMergePreflightTableCellMarkers.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordTable table = document.AddTable(1, 2);
                table.Rows[0].Cells[0].Edit(cell => ReplaceTableCellPreflightContent(
                    cell,
                    new Paragraph(new Run(new Text("{{#ShowLine}}"))),
                    new Paragraph(new Run(new Text("Line ")), CreatePreflightMergeField("LineName")),
                    new Paragraph(new Run(new Text("{{/ShowLine}}")))));
                table.Rows[0].Cells[1].Edit(cell => ReplaceTableCellPreflightContent(
                    cell,
                    new Paragraph(new Run(new Text("{{#each Tasks}}"))),
                    new Paragraph(new Run(new Text("Task ")), CreatePreflightMergeField("TaskName")),
                    new Paragraph(new Run(new Text("{{/each Tasks}}")))));
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Empty(document.ValidateDocument());

                WordTemplatePreflightReport report = WordMailMerge.PreflightTemplate(
                    document,
                    mergeFieldNames: new[] { "LineName", "TaskName" },
                    conditionNames: new[] { "ShowLine" },
                    repeatingBlockNames: new[] { "Tasks" });

                Assert.True(report.CanBindTemplate);
                Assert.Equal(2, report.MergeFieldCount);
                Assert.Equal(1, report.ConditionalBlockCount);
                Assert.Equal(1, report.RepeatingBlockCount);
                Assert.Equal(0, report.IssueCount);

                string json = report.ToJson();
                Assert.Contains("\"conditionalBlockNames\": [\"ShowLine\"]", json);
                Assert.Contains("\"repeatingBlockNames\": [\"Tasks\"]", json);

                string markdown = report.ToMarkdown();
                Assert.Contains("| Merge fields | 2 |", markdown);
                Assert.Contains("| Conditional blocks | 1 |", markdown);
                Assert.Contains("| Repeating blocks | 1 |", markdown);
            }
        }

        [Fact]
        public void Test_MailMerge_PreflightTemplateSeesHeaderFooterTemplateMarkersAfterSaveLoad() {
            string filePath = Path.Combine(_directoryWithFiles, "MailMergePreflightHeaderFooterMarkers.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Body");
                _ = document.PageSetup.Header;

                WordHeader header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
                header.AddParagraph("{{#ShowClientHeader}}");
                header.AddParagraph("Client: ")
                    .AddField(WordFieldType.MergeField, parameters: new List<string> { "\"ClientName\"" });
                header.AddParagraph("{{/ShowClientHeader}}");

                WordFooter footer = RequireSectionFooter(document, 0, HeaderFooterValues.Default);
                footer.AddParagraph("{{#each Signers}}");
                footer.AddParagraph("Signer: ")
                    .AddField(WordFieldType.MergeField, parameters: new List<string> { "\"SignerName\"" });
                footer.AddParagraph("{{/each Signers}}");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Empty(document.ValidateDocument());

                WordTemplatePreflightReport report = WordMailMerge.PreflightTemplate(
                    document,
                    mergeFieldNames: new[] { "ClientName", "SignerName" },
                    conditionNames: new[] { "ShowClientHeader" },
                    repeatingBlockNames: new[] { "Signers" });

                Assert.True(report.CanBindTemplate);
                Assert.Equal(2, report.MergeFieldCount);
                Assert.Equal(1, report.ConditionalBlockCount);
                Assert.Equal(1, report.RepeatingBlockCount);
                Assert.Equal(0, report.IssueCount);

                string json = report.ToJson();
                Assert.Contains("\"mergeFieldNames\": [\"ClientName\", \"SignerName\"]", json);
                Assert.Contains("\"conditionalBlockNames\": [\"ShowClientHeader\"]", json);
                Assert.Contains("\"repeatingBlockNames\": [\"Signers\"]", json);

                string markdown = report.ToMarkdown();
                Assert.Contains("| Merge fields | 2 |", markdown);
                Assert.Contains("| Conditional blocks | 1 |", markdown);
                Assert.Contains("| Repeating blocks | 1 |", markdown);
            }
        }

        [Fact]
        public void Test_MailMerge_PreflightTemplateSeesNotePartMergeFieldsAfterSaveLoad() {
            string filePath = Path.Combine(_directoryWithFiles, "MailMergePreflightNotePartFields.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Body").Edit(p => p.Append(new Run(new FootnoteReference { Id = 2 })));
                var footnotes = new Footnotes(
                    new Footnote(
                        new Paragraph(
                            new Run(new Text("Customer: ") { Space = SpaceProcessingModeValues.Preserve }),
                            CreatePreflightMergeField("NoteCustomer"))) {
                                Id = 2
                            });
                if (WordPartXml.Footnotes(document) == null) {
                    WordPartXml.AddPart(document, WordPackageView.FootnotesRelationshipType,
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml", "/word/footnotes", footnotes.OuterXml);
                } else {
                    WordPartXml.EditFootnotes(document, existing => {
                        existing.RemoveAllChildren();
                        existing.Append(footnotes.ChildElements.Select(child => child.CloneNode(true)));
                    });
                }
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                WordTemplatePreflightReport report = WordMailMerge.PreflightTemplate(
                    document,
                    mergeFieldNames: new[] { "NoteCustomer" });

                Assert.True(report.CanBindTemplate);
                Assert.Equal(1, report.MergeFieldCount);
                Assert.Equal(0, report.IssueCount);

                WordMailMerge.Execute(document, new Dictionary<string, string> {
                    ["notecustomer"] = "Contoso"
                });

                Footnote footnote = WordPartXml.Footnotes(document)!.Elements<Footnote>().Single(item => item.Id?.Value == 2);
                Assert.Contains("Contoso", footnote.InnerText, StringComparison.Ordinal);
                Assert.DoesNotContain("MERGEFIELD", footnote.InnerXml, StringComparison.Ordinal);
            }
        }

        [Fact]
        public void Test_MailMerge_ExecuteUsesPreflightCaseInsensitiveFieldMatching() {
            string filePath = Path.Combine(_directoryWithFiles, "MailMergePreflightCaseInsensitiveExecution.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Customer: ")
                    .AddField(WordFieldType.MergeField, parameters: new List<string> { "\"CustomerName\"" });

                WordTemplatePreflightReport report = WordMailMerge.PreflightTemplate(
                    document,
                    mergeFieldNames: new[] { "customername" });

                Assert.True(report.CanBindTemplate);

                WordMailMerge.Execute(document, new Dictionary<string, string> {
                    ["customername"] = "Alice"
                });

                string xml = WordPartXml.Document(document).InnerXml;
                Assert.Contains("Alice", WordPartXml.Body(document).InnerText, StringComparison.Ordinal);
                Assert.DoesNotContain("MERGEFIELD", xml, StringComparison.Ordinal);
            }
        }

        [Fact]
        public void Test_MailMerge_PreflightTemplateReportsUnsupportedWordNativeRecordControlFields() {
            string filePath = Path.Combine(_directoryWithFiles, "MailMergePreflightWordRecordControlFields.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Name: ")
                    .AddField(WordFieldType.MergeField, parameters: new List<string> { "\"Name\"" });
                document.AddParagraph("Next active: ").Edit(p => p.Append(new SimpleField(new Run(new Text("stale-next"))) {
                    Instruction = " NEXTIF \"Status\" = \"Active\" "
                }));
                WordPartXml.EditBody(document, body => body.Append(CreatePreflightComplexFieldParagraph(" SKIPIF \"Region\" <> \"EU\" ", "stale-skip")));
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                WordTemplatePreflightReport report = WordMailMerge.PreflightTemplate(
                    document,
                    mergeFieldNames: new[] { "Name" });

                Assert.False(report.CanBindTemplate);
                Assert.True(report.Can(WordTemplatePreflightCapability.BindMergeFields));
                Assert.Equal(1, report.MergeFieldCount);
                Assert.Equal(2, report.IssueCount);
                Assert.Contains(report.Issues, issue =>
                    issue.Kind == WordMailMergeTemplateIssueKind.UnsupportedMailMergeControlField &&
                    issue.Name == "NEXTIF" &&
                    issue.Message.Contains("NEXTIF", StringComparison.Ordinal));
                Assert.Contains(report.Issues, issue =>
                    issue.Kind == WordMailMergeTemplateIssueKind.UnsupportedMailMergeControlField &&
                    issue.Name == "SKIPIF" &&
                    issue.Message.Contains("SKIPIF", StringComparison.Ordinal));

                string json = report.ToJson();
                Assert.Contains("\"kind\": \"UnsupportedMailMergeControlField\"", json);
                Assert.Contains("\"name\": \"NEXTIF\"", json);
                Assert.Contains("\"name\": \"SKIPIF\"", json);

                string markdown = report.ToMarkdown();
                Assert.Contains("UnsupportedMailMergeControlField", markdown);
                Assert.Contains("Word-native mail-merge record-control field", markdown);
            }
        }

        private static SimpleField CreatePreflightMergeField(string name) {
            return new SimpleField(new Run(new Text("Placeholder"))) {
                Instruction = " MERGEFIELD  \"" + name + "\" "
            };
        }

        private static SdtRun CreatePreflightInlineComplexField(string instruction) {
            return new SdtRun(
                new SdtContentRun(
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(instruction)),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                    new Run(new Text("nested placeholder")),
                    new Run(new FieldChar { FieldCharType = FieldCharValues.End })));
        }

        private static Paragraph CreatePreflightComplexFieldParagraph(string instruction, string result) {
            return new Paragraph(
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode { Text = instruction }),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text(result)),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
        }

        private static void ReplaceTableCellPreflightContent(TableCell cell, params Paragraph[] paragraphs) {
            cell.RemoveAllChildren<Paragraph>();
            foreach (Paragraph paragraph in paragraphs) {
                cell.Append(paragraph);
            }
        }
    }
}
