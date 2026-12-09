using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_UpdateFields_EvaluatesIfFieldsFromNestedResults() {
            string filePath = Path.Combine(_directoryWithFiles, "UpdateFieldsIf.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.DocumentVariables["Status"] = "Active";
                WordPartXml.EditBody(document, body => {
                    // The nested DOCVARIABLE result takes part in a wildcard comparison; \* Upper applies to the selected text.
                    body.Append(FieldParagraph(ConditionalField(new object[] {
                        " IF \"", ConditionalField(new object[] { " DOCVARIABLE Status " }, "stale"), "\" = \"Act*\" \"on track\" \"blocked\" \\* Upper \\* MERGEFORMAT "
                    }, "stale-if")));
                    // Both sides are numbers, so 10 > 9 holds even though "10" sorts before "9" as text.
                    body.Append(FieldParagraph(ConditionalField(new object[] { " IF 10 > 9 \"numeric\" \"text\" " }, "stale-if")));
                    // Text comparison is case-sensitive.
                    body.Append(FieldParagraph(ConditionalField(new object[] { " IF \"abc\" = \"ABC\" \"same\" \"different\" " }, "stale-if")));
                    body.Append(FieldParagraph(ConditionalField(new object[] { " IF \"a\" ~ \"b\" \"x\" \"y\" " }, "stale-if")));
                });

                WordFieldUpdateReport report = document.UpdateFieldsAndGetReport();

                WordFieldUpdateResult[] ifResults = report.Results.Where(result => result.FieldType == WordFieldType.If).ToArray();
                Assert.Equal(new[] { "ON TRACK", "numeric", "different", null }, ifResults.Select(result => result.ResultText).ToArray());
                Assert.Equal(WordFieldUpdateStatus.Unsupported, ifResults[3].Status);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                string[] results = document.InspectFields()
                    .Where(field => field.InstructionText.TrimStart().StartsWith("IF", StringComparison.Ordinal))
                    .Select(field => field.ResultText)
                    .ToArray();
                Assert.Equal(new[] { "ON TRACK", "numeric", "different", "stale-if" }, results);
            }
        }

        [Fact]
        public void Test_MailMerge_EvaluatesIfFieldsWithNestedMergeFields() {
            string removedPath = Path.Combine(_directoryWithFiles, "MailMergeIfRemoved.docx");
            string keptPath = Path.Combine(_directoryWithFiles, "MailMergeIfKept.docx");
            var values = new Dictionary<string, string> { ["Name"] = "Alice", ["Amount"] = "150" };
            foreach ((string path, bool removeFields) in new[] { (removedPath, true), (keptPath, false) }) {
                using WordDocument document = WordDocument.Create(path);
                WordPartXml.EditBody(document, body => body.Append(FieldParagraph(ConditionalField(new object[] {
                    " IF ", ConditionalField(new object[] { " MERGEFIELD Amount " }, "«Amount»"),
                    " >= 100 \"Gold for ", ConditionalField(new object[] { " MERGEFIELD Name " }, "«Name»"), "\" \"Standard\" "
                }, "«IF»"))));

                WordMailMergeExecutionReport report = WordMailMerge.ExecuteWithReport(document, values, removeFields);

                Assert.True(report.IsComplete);
                Assert.Contains(report.Fields, field => field.Name == "IF" && field.Value == "Gold for Alice");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(removedPath)) {
                Assert.Equal("Gold for Alice", string.Concat(WordPartXml.Body(document).Descendants<Text>().Select(text => text.Text)));
                Assert.Empty(WordPartXml.Body(document).Descendants<FieldCode>());
            }
            using (WordDocument document = WordDocument.Load(keptPath)) {
                WordFieldInfo ifField = Assert.Single(document.InspectFields(), field => field.InstructionText.TrimStart().StartsWith("IF", StringComparison.Ordinal));
                Assert.Equal("Gold for Alice", ifField.ResultText);
                Assert.Equal(3, WordPartXml.Body(document).Descendants<FieldChar>().Count(marker => marker.FieldCharType?.Value == FieldCharValues.Begin));
            }
        }

        [Fact]
        public void Test_MailMerge_IfFieldsTreatMergedValuesAsLiteralText() {
            using WordDocument document = WordDocument.Create();
            var values = new Dictionary<string, string> { ["Share"] = @"\\server\docs", ["Name"] = "Ann \"Bee\" Lee", ["City"] = "New York" };
            WordPartXml.EditBody(document, body => {
                // A UNC path inside quotes keeps both leading backslashes.
                body.Append(FieldParagraph(ConditionalField(new object[] {
                    " IF 1 = 1 \"", ConditionalField(new object[] { " MERGEFIELD Share " }, "«Share»"), "\" \"none\" "
                }, "«IF»")));
                // A value with quotes stays one argument.
                body.Append(FieldParagraph(ConditionalField(new object[] {
                    " IF 1 = 1 \"Dear ", ConditionalField(new object[] { " MERGEFIELD Name " }, "«Name»"), "\" \"none\" "
                }, "«IF»")));
                // A value with a space compares as one expression even without quotes around the field.
                body.Append(FieldParagraph(ConditionalField(new object[] {
                    " IF ", ConditionalField(new object[] { " MERGEFIELD City " }, "«City»"), " = \"New York\" \"match\" \"other\" "
                }, "«IF»")));
                // An escaped quote split across instruction runs keeps the text quoted, so the value stays inside it.
                body.Append(FieldParagraph(ConditionalField(new object[] {
                    " IF 1 = 1 \"Say \\", "\" ", ConditionalField(new object[] { " MERGEFIELD Name " }, "«Name»"), "\" \"none\" "
                }, "«IF»")));
            });

            WordMailMergeExecutionReport report = WordMailMerge.ExecuteWithReport(document, values);

            Assert.True(report.IsComplete);
            Assert.Equal(new[] { @"\\server\docs", "Dear Ann \"Bee\" Lee", "match", "Say \" Ann \"Bee\" Lee" },
                document.Paragraphs.Select(paragraph => paragraph.Text).Where(text => text.Length > 0).ToArray());
        }

        [Fact]
        public void Test_UpdateFields_IfFieldsTreatNestedResultsAsLiteralText() {
            using WordDocument document = WordDocument.Create();
            document.DocumentVariables["Share"] = @"\\server\docs";
            document.DocumentVariables["Name"] = "Ann \"Bee\" Lee";
            document.DocumentVariables["City"] = "New York";
            WordPartXml.EditBody(document, body => {
                body.Append(FieldParagraph(ConditionalField(new object[] {
                    " IF 1 = 1 \"", ConditionalField(new object[] { " DOCVARIABLE Share " }, "stale"), "\" \"none\" "
                }, "stale-if")));
                body.Append(FieldParagraph(ConditionalField(new object[] {
                    " IF 1 = 1 \"Dear ", ConditionalField(new object[] { " DOCVARIABLE Name " }, "stale"), "\" \"none\" "
                }, "stale-if")));
                body.Append(FieldParagraph(ConditionalField(new object[] {
                    " IF ", ConditionalField(new object[] { " DOCVARIABLE City " }, "stale"), " = \"New York\" \"match\" \"other\" "
                }, "stale-if")));
            });

            WordFieldUpdateReport report = document.UpdateFieldsAndGetReport();

            Assert.Equal(new[] { @"\\server\docs", "Dear Ann \"Bee\" Lee", "match" },
                report.Results.Where(result => result.FieldType == WordFieldType.If).Select(result => result.ResultText).ToArray());
        }

        [Fact]
        public void Test_IfFields_EmptyInstructionRunsDoNotSplitAdjacentNestedResults() {
            using (WordDocument document = WordDocument.Create()) {
                document.DocumentVariables["Left"] = "1";
                document.DocumentVariables["Right"] = "2";
                WordPartXml.EditBody(document, body => body.Append(FieldParagraph(ConditionalField(new object[] {
                    " IF ", ConditionalField(new object[] { " DOCVARIABLE Left " }, "stale"), "",
                    ConditionalField(new object[] { " DOCVARIABLE Right " }, "stale"), " = 12 \"yes\" \"no\" "
                }, "stale-if"))));

                WordFieldUpdateReport report = document.UpdateFieldsAndGetReport();

                Assert.Equal("yes", Assert.Single(report.Results, result => result.FieldType == WordFieldType.If).ResultText);
            }

            using (WordDocument document = WordDocument.Create()) {
                WordPartXml.EditBody(document, body => body.Append(FieldParagraph(ConditionalField(new object[] {
                    " IF ", ConditionalField(new object[] { " MERGEFIELD A " }, "«A»"), "",
                    ConditionalField(new object[] { " MERGEFIELD B " }, "«B»"), " = 12 \"yes\" \"no\" "
                }, "«IF»"))));

                WordMailMergeExecutionReport report = WordMailMerge.ExecuteWithReport(document, new Dictionary<string, string> { ["A"] = "1", ["B"] = "2" }, true);

                Assert.Contains(report.Fields, field => field.Name == "IF" && field.Value == "yes");
            }
        }

        [Theory]
        [InlineData("")]
        [InlineData("X")]
        public void Test_IfFields_AdjacentNestedResultsFormOneOperand(string suffix) {
            string comparison = suffix + " = \"New York" + suffix + "\" \"yes\" \"no\" ";
            using (WordDocument document = WordDocument.Create()) {
                document.DocumentVariables["Left"] = "New ";
                document.DocumentVariables["Right"] = "York";
                WordPartXml.EditBody(document, body => body.Append(FieldParagraph(ConditionalField(new object[] {
                    " IF ", ConditionalField(new object[] { " DOCVARIABLE Left " }, "stale"),
                    ConditionalField(new object[] { " DOCVARIABLE Right " }, "stale"), comparison
                }, "stale-if"))));

                WordFieldUpdateReport report = document.UpdateFieldsAndGetReport();

                Assert.Equal("yes", Assert.Single(report.Results, result => result.FieldType == WordFieldType.If).ResultText);
            }

            using (WordDocument document = WordDocument.Create()) {
                WordPartXml.EditBody(document, body => body.Append(FieldParagraph(ConditionalField(new object[] {
                    " IF ", ConditionalField(new object[] { " MERGEFIELD Left " }, "«Left»"),
                    ConditionalField(new object[] { " MERGEFIELD Right " }, "«Right»"), comparison
                }, "«IF»"))));

                WordMailMergeExecutionReport report = WordMailMerge.ExecuteWithReport(document, new Dictionary<string, string> { ["Left"] = "New ", ["Right"] = "York" }, true);

                Assert.Contains(report.Fields, field => field.Name == "IF" && field.Value == "yes");
            }
        }

        [Theory]
        [InlineData("*abc", "*", "yes")]
        [InlineData("abc", "*", "yes")]
        [InlineData("abc", "a*c", "yes")]
        [InlineData("abd", "a*c", "no")]
        public void Test_IfFields_StarInThePatternIsAWildcardEvenWhereTheTextHasOne(string text, string pattern, string expected) {
            using WordDocument document = WordDocument.Create();
            WordPartXml.EditBody(document, body => body.Append(FieldParagraph(ConditionalField(new object[] {
                " IF \"" + text + "\" = \"" + pattern + "\" \"yes\" \"no\" "
            }, "stale"))));

            WordFieldUpdateReport report = document.UpdateFieldsAndGetReport();

            Assert.Equal(expected, Assert.Single(report.Results, result => result.FieldType == WordFieldType.If).ResultText);
        }

        [Fact]
        public void Test_MailMerge_IfWithAFailedNestedIfIsReportedAndLeftInPlace() {
            using WordDocument document = WordDocument.Create();
            WordPartXml.EditBody(document, body => body.Append(FieldParagraph(ConditionalField(new object[] {
                " IF ", ConditionalField(new object[] { " IF 1 ~ 1 \"a\" \"b\" " }, "a"), " = \"a\" \"",
                ConditionalField(new object[] { " MERGEFIELD Name " }, "«Name»"), "\" \"none\" "
            }, "«IF»"))));

            WordMailMergeExecutionReport report = WordMailMerge.ExecuteWithReport(document, new Dictionary<string, string> { ["Name"] = "Alice" });

            Assert.False(report.IsComplete);
            Assert.Equal(2, report.Fields.Count(field => field.Name == "IF" && field.Status == WordMailMergeFieldStatus.MalformedField));
            Assert.DoesNotContain(report.Fields, field => field.Name == "IF" && field.Status == WordMailMergeFieldStatus.Merged);
            Assert.Single(report.Fields, field => field.Name == "Name" && field.Status == WordMailMergeFieldStatus.Merged);
            // Both IF fields stay in the document; only the nested merge field is replaced.
            Assert.Equal(2, WordPartXml.Body(document).Descendants<FieldChar>().Count(marker => marker.FieldCharType?.Value == FieldCharValues.Begin));
        }

        // Relies on garbage collection, so it runs with the opt-in memory evidence rather than in CI.
        [Fact]
        [Trait("Category", "Performance")]
        public void Test_MailMergeBatch_ReleasesRecordsOfFinishedOutputs() {
            string templatePath = Path.Combine(_directoryWithFiles, "MailMergeReleaseTemplate.docx");
            using (WordDocument document = WordDocument.Create(templatePath)) {
                WordPartXml.EditBody(document, body => body.Append(FieldParagraph(ConditionalField(new object[] { " MERGEFIELD Name " }, "«Name»"))));
                document.Save();
            }

            var issued = new List<WeakReference>();
            IEnumerable<IDictionary<string, string>> Records() {
                for (int index = 0; index < 4; index++) {
                    var record = new Dictionary<string, string> { ["Name"] = "N" + index };
                    issued.Add(new WeakReference(record));
                    yield return record;
                }
            }

            var stillAlive = new List<int>();
            WordMailMerge.ExecuteBatch(templatePath, Records(), (index, values) => {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                stillAlive.AddRange(Enumerable.Range(0, index).Where(earlier => issued[earlier].IsAlive));
                return Path.Combine(_directoryWithFiles, "MailMergeRelease-" + index + ".docx");
            });

            Assert.Empty(stillAlive);
        }

        [Fact]
        public void Test_MailMerge_NestedFieldsOfAnIfThatFailsStillMerge() {
            using WordDocument document = WordDocument.Create();
            WordPartXml.EditBody(document, body => body.Append(FieldParagraph(ConditionalField(new object[] {
                " IF 1 ~ 1 \"", ConditionalField(new object[] { " MERGEFIELD Name " }, "«Name»"), "\" \"x\" "
            }, "«IF»"))));

            WordMailMergeExecutionReport report = WordMailMerge.ExecuteWithReport(document, new Dictionary<string, string> { ["Name"] = "Alice" });

            Assert.Contains(report.Fields, field => field.Name == "IF" && field.Status == WordMailMergeFieldStatus.MalformedField);
            Assert.Single(report.Fields, field => field.Name == "Name" && field.Status == WordMailMergeFieldStatus.Merged);
            Assert.Contains("Alice", string.Concat(WordPartXml.Body(document).Descendants<Text>().Select(text => text.Text)));
        }

        [Fact]
        public void Test_MailMergeBatch_NextIfAndSkipIfControlRecordsPerOutput() {
            string templatePath = Path.Combine(_directoryWithFiles, "MailMergeRecordControlTemplate.docx");
            using (WordDocument document = WordDocument.Create(templatePath)) {
                WordPartXml.EditBody(document, body => {
                    body.Append(FieldParagraph(ConditionalField(new object[] {
                        " SKIPIF ", ConditionalField(new object[] { " MERGEFIELD Region " }, "«Region»"), " = \"EU\" "
                    }, string.Empty)));
                    body.Append(FieldParagraph(ConditionalField(new object[] { " MERGEREC " }, "«rec»"), new Run(new Text(" ") { Space = SpaceProcessingModeValues.Preserve }),
                        ConditionalField(new object[] { " MERGEFIELD Name " }, "«Name»")));
                    body.Append(FieldParagraph(ConditionalField(new object[] {
                        " NEXTIF ", ConditionalField(new object[] { " MERGEFIELD Region " }, "«Region»"), " = \"US\" "
                    }, string.Empty)));
                    body.Append(FieldParagraph(ConditionalField(new object[] { " MERGEREC " }, "«rec»"), new Run(new Text(" ") { Space = SpaceProcessingModeValues.Preserve }),
                        ConditionalField(new object[] { " MERGEFIELD Name " }, "«Name»")));
                });
                document.Save();
            }

            var records = new[] { ("A", "US"), ("B", "US"), ("C", "EU"), ("D", "CA"), ("E", "US") }
                .Select(record => (IDictionary<string, string>)new Dictionary<string, string> { ["Name"] = record.Item1, ["Region"] = record.Item2 })
                .ToList();
            WordMailMergeBatchResult result = WordMailMerge.ExecuteBatchWithReport(templatePath, records,
                (index, values) => Path.Combine(_directoryWithFiles, "MailMergeRecordControl-" + values["Name"] + ".docx"));

            Assert.Equal(new[] { 0, 3, 4 }, result.Items.Select(item => item.RecordIndex).ToArray());
            Assert.Equal(new[] { 2, 1, 1 }, result.Items.Select(item => item.RecordCount).ToArray());
            Assert.Equal(new[] { 2 }, result.SkippedRecordIndexes);
            Assert.Equal(
                new[] { "|1 A||2 B", "|4 D||4 D", "|5 E||6 " },
                result.OutputPaths.Select(path => {
                    using WordDocument output = WordDocument.Load(path);
                    return string.Join("|", WordPartXml.Body(output).Elements<Paragraph>()
                        .Select(paragraph => string.Concat(paragraph.Descendants<Text>().Select(text => text.Text))));
                }).ToArray());
        }

        private static Paragraph FieldParagraph(params object[] parts) =>
            new Paragraph(parts.SelectMany(part => part is OpenXmlElement element ? new[] { element } : (IEnumerable<OpenXmlElement>)part));

        private static IEnumerable<OpenXmlElement> ConditionalField(object[] instruction, string result) {
            yield return new Run(new FieldChar { FieldCharType = FieldCharValues.Begin });
            foreach (object part in instruction) {
                if (part is string text) {
                    yield return new Run(new FieldCode(text) { Space = SpaceProcessingModeValues.Preserve });
                } else {
                    foreach (OpenXmlElement nested in (IEnumerable<OpenXmlElement>)part) yield return nested;
                }
            }
            yield return new Run(new FieldChar { FieldCharType = FieldCharValues.Separate });
            if (result.Length > 0) yield return new Run(new Text(result) { Space = SpaceProcessingModeValues.Preserve });
            yield return new Run(new FieldChar { FieldCharType = FieldCharValues.End });
        }
    }
}
