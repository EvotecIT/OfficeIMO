using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Word.Legacy;
using OfficeIMO.Word;
using OfficeIMO.Word.LegacyDoc;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void LegacyDoc_WriteAssessment_UsesTheRealWriterWithoutCommittingAnArtifact() {
            using (WordDocument supportedDocument = WordDocument.Create()) {
                supportedDocument.AddParagraph("Assessment body");

                DocWriteAssessment supported = supportedDocument.AssessLegacyDocWrite();

                Assert.True(supported.IsSupported);
                Assert.Equal("legacy-doc-write-supported", supported.DiagnosticCode);
                Assert.True(supported.EncodedByteCount > 0);
                Assert.Same(supported, supported.EnsureSupported());

                DocWriteAssessment limited = supportedDocument.AssessLegacyDocWrite(new WordSaveOptions { MaxOutputBytes = 64 });
                Assert.False(limited.IsSupported);
                Assert.Equal("legacy-doc-write-output-limit", limited.DiagnosticCode);
            }

            byte[] unsupportedBytes = LegacyDocTestBuilder.CreateSimpleDocWithUnsupportedFeatureStorage("Preserve-only body");
            using WordDocument unsupportedDocument = WordDocument.Load(new MemoryStream(unsupportedBytes));

            DocWriteAssessment unsupported = unsupportedDocument.AssessLegacyDocWrite();

            Assert.False(unsupported.IsSupported);
            Assert.Equal("legacy-doc-write-unsupported", unsupported.DiagnosticCode);
            Assert.Null(unsupported.EncodedByteCount);
            Assert.Throws<NotSupportedException>(() => unsupported.EnsureSupported());
        }

        [Fact]
        public void LegacyDoc_WriteAssessment_DoesNotNormalizeTheLiveDocument() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Assessment must not mutate this document");
            WordPartXml.EditBody(document, body => {
                SectionProperties sectionProperties = Assert.Single(body.Elements<SectionProperties>());
                sectionProperties.Remove();
                body.PrependChild(sectionProperties);
            });
            string bodyBeforeAssessment = WordPartXml.Body(document).OuterXml;

            DocWriteAssessment assessment = document.AssessLegacyDocWrite();

            Assert.True(assessment.IsSupported);
            Assert.Equal(bodyBeforeAssessment, WordPartXml.Body(document).OuterXml);
        }

        [Fact]
        public void LegacyDoc_SaveErrorNamesTheUnsupportedValue() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Bordered page");
            WordPartXml.EditSectionProperties(document.Sections[0], properties => {
                var borders = new PageBorders(new TopBorder { Val = BorderValues.Single, Size = 4U });
                borders.SetAttribute(new OpenXmlAttribute("w", "display", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "everyOtherPage"));
                properties.Append(borders);
            });

            OfficeConversionException failure = Assert.Throws<OfficeConversionException>(() =>
                document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));

            Assert.Equal("Native DOC saving does not support section page border display 'everyOtherPage'.",
                Assert.Single(failure.Report.Diagnostics).Message);
        }

        [Fact]
        public void LegacyDoc_WriteAssessment_PreservesAutomaticTocRefreshState() {
            using WordDocument document = WordDocument.Create();
            document.AddTableOfContents();
            var heading = document.AddParagraph("Assessment heading");
            heading.Style = WordParagraphStyle.Heading1;
            document.AutoUpdateToc = true;

            DocWriteAssessment assessment = document.AssessLegacyDocWrite();
            OfficeConversionException saveFailure = Assert.Throws<OfficeConversionException>(() =>
                document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));

            Assert.False(assessment.IsSupported);
            Assert.Equal("legacy-doc-write-unsupported", assessment.DiagnosticCode);
            Assert.Equal(Assert.Single(saveFailure.Report.Diagnostics).Message, assessment.Message);
        }

        [Fact]
        public void LegacyDoc_WriteAssessment_AssessesReadOnlyDocumentsThroughAWritableClone() {
            string path = Path.Combine(_directoryWithFiles, "LegacyDocReadOnlyAssessment.docx");
            using (WordDocument created = WordDocument.Create(path)) {
                created.AddParagraph("Read-only assessment body");
                created.Save();
            }

            using WordDocument readOnly = WordDocument.Load(path, new WordLoadOptions {
                AccessMode = OfficeDocumentAccessMode.ReadOnly
            });

            DocWriteAssessment assessment = readOnly.AssessLegacyDocWrite();

            Assert.True(assessment.IsSupported);
            Assert.Equal("legacy-doc-write-supported", assessment.DiagnosticCode);
            Assert.True(assessment.EncodedByteCount > 0);
        }

        [Fact]
        public void LegacyDoc_WriteAssessment_ReportsSignedDocumentSavePolicyWithoutThrowing() {
            string path = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            using (WordDocument created = WordDocument.Create(path)) {
                created.AddParagraph("Signed assessment body");
                created.Save();
            }
            AddDigitalSignatureMetadata(path, CreateSignatureXml());

            using WordDocument signed = WordDocument.Load(path);
            DocWriteAssessment assessment = signed.AssessLegacyDocWrite();

            Assert.False(assessment.IsSupported);
            Assert.Equal("legacy-doc-write-unsupported", assessment.DiagnosticCode);
            Assert.Null(assessment.EncodedByteCount);
            Assert.Contains("SignatureMutationPolicy", assessment.Message, StringComparison.Ordinal);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void LegacyDoc_WriteAssessment_ReportsMissingDocumentStructureWithoutThrowing(bool removeMainPart) {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Body removed from the package");
            if (removeMainPart) {
                WordPackageXml.DeletePart(document, WordPackageXml.Main(document));
            } else {
                WordPartXml.EditDocument(document, markup => markup.Body!.Remove());
            }

            DocWriteAssessment assessment = document.AssessLegacyDocWrite();

            Assert.False(assessment.IsSupported);
            Assert.Equal("legacy-doc-write-unsupported", assessment.DiagnosticCode);
            Assert.Null(assessment.EncodedByteCount);
            Assert.Contains("body is missing", assessment.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void LegacyDoc_Convert_DocxToDocAndBack_RoundTripsSupportedContent() {
            string docxPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string docPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            string roundTripPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");

            using (WordDocument document = WordDocument.Create()) {
                document.AddParagraph("Conversion first paragraph");
                document.AddParagraph("Conversion second paragraph");
                document.Save(docxPath);
            }

            WordDocumentConversionResult toDoc = WordDocument.Convert(docxPath, docPath);

            toDoc.ThrowIfLoss();
            Assert.Equal(docPath, toDoc.Value);
            Assert.Equal(WordFileFormat.Docx, toDoc.Report.SourceFormat);
            Assert.Equal(WordFileFormat.Doc, toDoc.Report.DestinationFormat);
            Assert.False(toDoc.HasLoss);

            AssertOleCompoundFile(docPath);
            using (WordDocument legacy = WordDocument.Load(docPath)) {
                Assert.True(legacy.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(legacy.LegacyDocUnsupportedFeatures);
                Assert.Contains(legacy.Paragraphs, paragraph => paragraph.Text == "Conversion first paragraph");
                Assert.Contains(legacy.Paragraphs, paragraph => paragraph.Text == "Conversion second paragraph");
            }

            WordDocumentConversionResult toDocx = WordDocument.Convert(docPath, roundTripPath);

            Assert.Equal(WordFileFormat.Doc, toDocx.Report.SourceFormat);
            Assert.Equal(WordFileFormat.Docx, toDocx.Report.DestinationFormat);

            using WordDocument roundTrip = WordDocument.Load(roundTripPath);
            Assert.False(roundTrip.SourceFormat == WordFileFormat.Doc);
            Assert.Contains(roundTrip.Paragraphs, paragraph => paragraph.Text == "Conversion first paragraph");
            Assert.Contains(roundTrip.Paragraphs, paragraph => paragraph.Text == "Conversion second paragraph");
        }

        [Fact]
        public void LegacyDoc_Convert_BlocksUnsupportedLegacyContentUnlessLossIsAllowed() {
            string docPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            string blockedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string allowedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            File.WriteAllBytes(docPath, LegacyDocTestBuilder.CreateSimpleDocWithUnsupportedFeatureStorage("Preserve-only body"));

            WordDocumentConversionException exception = Assert.Throws<WordDocumentConversionException>(() => WordDocument.Convert(docPath, blockedPath));

            Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, exception.Reason);
            Assert.True(exception.Result.HasLoss);
            Assert.Contains(exception.Result.Report.NativeDiagnostics, diagnostic => diagnostic.Category == OfficeConversionDiagnosticCategory.DataLoss);
            Assert.False(File.Exists(blockedPath));

            WordDocumentConversionResult result = WordDocument.Convert(docPath, allowedPath, new WordDocumentConversionOptions {
                LossPolicy = OfficeConversionLossPolicy.Allow
            });

            Assert.True(result.HasLoss);
            Assert.Equal(allowedPath, result.RequireValue());
            Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());

            using WordDocument converted = WordDocument.Load(allowedPath);
            Assert.False(converted.SourceFormat == WordFileFormat.Doc);
            Assert.Contains(converted.Paragraphs, paragraph => paragraph.Text == "Preserve-only body");
        }

        [Fact]
        public void LegacyDoc_Convert_ContentDetectionAppliesImportOptionsDespiteMisleadingExtension() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            File.WriteAllBytes(sourcePath, LegacyDocTestBuilder.CreateSimpleDoc("Physical DOC"));

            InvalidDataException exception = Assert.Throws<InvalidDataException>(() =>
                WordDocument.Convert(sourcePath, destinationPath, new WordDocumentConversionOptions {
                    LossPolicy = OfficeConversionLossPolicy.Allow,
                    LegacyDocImportOptions = new LegacyDocImportOptions { MaxInputBytes = 1 }
                }));

            Assert.Contains("configured maximum size", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("1", exception.Message, StringComparison.Ordinal);
            Assert.False(File.Exists(destinationPath));
        }

        [Fact]
        public void LegacyDoc_Convert_DoesNotApplyLegacyInputLimitToOpenXml() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Open XML source");
                document.Save();
            }

            WordDocumentConversionResult result = WordDocument.Convert(
                sourcePath,
                destinationPath,
                new WordDocumentConversionOptions {
                    LegacyDocImportOptions = new LegacyDocImportOptions { MaxInputBytes = 1 }
                });

            result.ThrowIfLoss();
            Assert.Equal(destinationPath, result.Value);
            using WordDocument converted = WordDocument.Load(destinationPath);
            Assert.Equal(WordFileFormat.Doc, converted.SourceFormat);
            Assert.Contains(converted.Paragraphs, paragraph => paragraph.Text == "Open XML source");
        }

        [Fact]
        public void LegacyDoc_Convert_CannotSuppressDiscoveryToBypassLossPolicy() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            File.WriteAllBytes(sourcePath, LegacyDocTestBuilder.CreateSimpleDocWithUnsupportedFeatureStorage("Safety gate"));

            WordDocumentConversionException exception = Assert.Throws<WordDocumentConversionException>(() =>
                WordDocument.Convert(sourcePath, destinationPath, new WordDocumentConversionOptions {
                    LegacyDocImportOptions = new LegacyDocImportOptions { ReportUnsupportedContent = false }
                }));

            Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, exception.Reason);
            Assert.True(exception.Result.HasLoss);
            Assert.False(File.Exists(destinationPath));
        }

        [Fact]
        public void LegacyDoc_Convert_DefaultConflictPolicyPreservesExistingDestination() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            byte[] existing = { 1, 2, 3, 4 };
            using (WordDocument document = WordDocument.Create()) {
                document.AddParagraph("Conflict policy");
                document.Save(sourcePath);
            }
            File.WriteAllBytes(destinationPath, existing);

            WordDocumentConversionException exception = Assert.Throws<WordDocumentConversionException>(() =>
                WordDocument.Convert(sourcePath, destinationPath));

            Assert.Equal(OfficeConversionFailureReason.DestinationExists, exception.Reason);
            Assert.Equal(existing, File.ReadAllBytes(destinationPath));

            WordDocumentConversionResult replaced = WordDocument.Convert(sourcePath, destinationPath, new WordDocumentConversionOptions {
                FileConflict = OfficeFileConflictPolicy.Replace
            });
            Assert.True(replaced.Report.ReplacedExistingFile);
            AssertOleCompoundFile(destinationPath);
        }

        [Fact]
        public void LegacyDoc_Convert_ReplacePreservesReadOnlyDestination() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            byte[] originalBytes = { 1, 2, 3, 4 };
            using (WordDocument document = WordDocument.Create()) {
                document.AddParagraph("Read-only conversion target");
                document.Save(sourcePath);
            }
            File.WriteAllBytes(destinationPath, originalBytes);
            var destination = new FileInfo(destinationPath) { IsReadOnly = true };

            try {
                Assert.Throws<IOException>(() => WordDocument.Convert(sourcePath, destinationPath, new WordDocumentConversionOptions {
                    FileConflict = OfficeFileConflictPolicy.Replace
                }));

                Assert.Equal(originalBytes, File.ReadAllBytes(destinationPath));
            } finally {
                destination.IsReadOnly = false;
            }
        }

        [Fact]
        public void LegacyDoc_Convert_RejectsSamePhysicalFormat() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            using (WordDocument document = WordDocument.Create()) {
                document.AddParagraph("Already DOCX");
                document.Save(sourcePath);
            }

            WordDocumentConversionException exception = Assert.Throws<WordDocumentConversionException>(() =>
                WordDocument.Convert(sourcePath, destinationPath));

            Assert.Equal(OfficeConversionFailureReason.SameFormat, exception.Reason);
            Assert.False(File.Exists(destinationPath));
        }

        [Fact]
        public void Convert_ModernDocumentToTemplate_UsesConcreteFormatDescriptors() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".dotx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Reusable template content");
                document.Save();
            }

            WordDocumentConversionResult result = WordDocument.Convert(sourcePath, destinationPath);

            Assert.Equal("Word.Docx", result.Report.SourceFormatDescriptor.Id);
            Assert.Equal("Word.Dotx", result.Report.DestinationFormatDescriptor.Id);
            Assert.Equal(OfficeDocumentKind.Template, result.Report.DestinationFormatDescriptor.DocumentKind);
            result.ThrowIfLoss();
            Assert.Equal(destinationPath, result.Value);
            using WordprocessingDocument package = WordprocessingDocument.Open(destinationPath, false);
            Assert.Equal(WordprocessingDocumentType.Template, package.DocumentType);
        }

        [Fact]
        public void Convert_ModernDocumentToBinaryTemplate_WritesTemplateFibAndRoundTripsKind() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string templatePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".dot");
            string roundTripPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Binary template content");
                document.Save();
            }

            WordDocumentConversionResult template = WordDocument.Convert(sourcePath, templatePath);

            Assert.Equal("Word.Dot", template.Report.DestinationFormatDescriptor.Id);
            Assert.Equal(OfficeDocumentKind.Template, template.Report.DestinationFormatDescriptor.DocumentKind);
            byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(templatePath), "WordDocument");
            ushort fibFlags = BitConverter.ToUInt16(wordDocumentStream, 0x0A);
            Assert.NotEqual(0, fibFlags & 0x0001);

            WordDocumentConversionResult roundTrip = WordDocument.Convert(templatePath, roundTripPath);
            Assert.Equal("Word.Dot", roundTrip.Report.SourceFormatDescriptor.Id);
            using WordDocument converted = WordDocument.Load(roundTripPath);
            Assert.Contains(converted.Paragraphs, paragraph => paragraph.Text == "Binary template content");
        }

        [Fact]
        public void AnalyzeConversion_ReturnsSamePolicySurfaceWithoutCreatingOutput() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".dot");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Preflight only");
                document.Save();
            }

            WordDocumentConversionReport report = WordDocument.AnalyzeConversion(sourcePath, destinationPath);

            Assert.Equal("Word.Docx", report.SourceFormatDescriptor.Id);
            Assert.Equal("Word.Dot", report.DestinationFormatDescriptor.Id);
            Assert.True(report.Compatibility.IsStrictlyCompatible);
            Assert.False(File.Exists(destinationPath));
        }

        [Fact]
        public void Convert_MacroDocumentToMacroFreeDocument_BlocksOrReportsRemoval() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docm");
            string blockedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string allowedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Macro carrier");
                document.SetVbaProjectBytes(File.ReadAllBytes(Path.Combine(_directoryDocuments, "vbaProject.bin")));
                document.Save();
            }

            WordDocumentConversionException blocked = Assert.Throws<WordDocumentConversionException>(() =>
                WordDocument.Convert(sourcePath, blockedPath));

            Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, blocked.Reason);
            OfficeConversionDiagnostic finding = Assert.Single(blocked.Result.Report.NativeDiagnostics,
                diagnostic => diagnostic.Code == "word-vba-project-removed");
            Assert.Equal(OfficeCompatibilityState.Blocked, finding.CompatibilityState);
            Assert.True(finding.CompatibilityImpact.HasFlag(OfficeCompatibilityImpacts.Security));
            Assert.False(File.Exists(blockedPath));

            WordDocumentConversionResult allowed = WordDocument.Convert(sourcePath, allowedPath,
                new WordDocumentConversionOptions { CompatibilityMode = OfficeCompatibilityMode.BestEffort });

            Assert.True(allowed.HasLoss);
            Assert.Equal(OfficeCompatibilityMode.BestEffort, allowed.Report.Compatibility.Mode);
            using WordDocument converted = WordDocument.Load(allowedPath);
            Assert.False(converted.HasVbaProject);
        }

        [Fact]
        public void LegacyDoc_Convert_DisablesOpenSettingsAutoSaveForSourceIsolation() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            using (WordDocument document = WordDocument.Create()) {
                document.AddParagraph("Source must remain untouched");
                document.Save(sourcePath);
            }
            File.SetLastWriteTimeUtc(sourcePath, new DateTime(2001, 1, 1, 0, 0, 0, DateTimeKind.Utc));
            byte[] sourceBytes = File.ReadAllBytes(sourcePath);
            DateTime sourceWriteTime = File.GetLastWriteTimeUtc(sourcePath);

            WordDocumentConversionException exception = Assert.Throws<WordDocumentConversionException>(() =>
                WordDocument.Convert(sourcePath, destinationPath, new WordDocumentConversionOptions {
                    PackageOptions = new OfficeOpenXmlPackageOptions()
                }));

            Assert.Equal(OfficeConversionFailureReason.SameFormat, exception.Reason);
            Assert.Equal(sourceBytes, File.ReadAllBytes(sourcePath));
            Assert.Equal(sourceWriteTime, File.GetLastWriteTimeUtc(sourcePath));
            Assert.False(File.Exists(destinationPath));
        }

        [Fact]
        public void LegacyDoc_Convert_BlocksPreservedLegacyMetadataUnlessLossIsAllowed() {
            string docPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            string blockedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string allowedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            const ushort pictureFlag = 0x0008;
            File.WriteAllBytes(docPath, LegacyDocTestBuilder.CreateSimpleDocWithFibFlags(pictureFlag, "Picture body"));

            WordDocumentConversionException exception = Assert.Throws<WordDocumentConversionException>(() => WordDocument.Convert(docPath, blockedPath));

            Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, exception.Reason);
            Assert.True(exception.Result.HasLoss);
            Assert.False(File.Exists(blockedPath));

            WordDocument.Convert(docPath, allowedPath, new WordDocumentConversionOptions {
                LossPolicy = OfficeConversionLossPolicy.Allow
            });

            using WordDocument converted = WordDocument.Load(allowedPath);
            Assert.False(converted.SourceFormat == WordFileFormat.Doc);
            Assert.Contains(converted.Paragraphs, paragraph => paragraph.Text == "Picture body");
        }

        [Fact]
        public void LegacyDoc_NormalSave_BlocksKnownImportLossUnlessExplicitlyAllowed() {
            string docPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            string blockedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string allowedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            File.WriteAllBytes(docPath, LegacyDocTestBuilder.CreateSimpleDocWithUnsupportedFeatureStorage("Normal save loss gate"));

            using WordDocument document = WordDocument.Load(docPath);

            Assert.Throws<OfficeConversionException>(() => document.Save(blockedPath));
            Assert.False(File.Exists(blockedPath));

            document.Save(allowedPath, new WordSaveOptions {
                LossPolicy = OfficeLossPolicy.Report
            });

            using WordDocument saved = WordDocument.Load(allowedPath);
            Assert.Contains(saved.Paragraphs, paragraph => paragraph.Text == "Normal save loss gate");
        }

        [Fact]
        public void LegacyDoc_Convert_ChartAndSmartArtUsePolicyDrivenVisualFallback() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string blockedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            string visualPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Executive scorecard");
                WordChart chart = document.AddChart(OfficeIMO.OfficeChartType.Pie,
                    new OfficeIMO.OfficeChartData(new[] { "Complete", "Remaining" }, new[] { new OfficeIMO.OfficeSeries("Values", new double[] { 72, 28 }) }),
                    new WordChartOptions { Title = "Delivery status", Width = OfficeIMO.OfficeLength.Pixels(420), Height = OfficeIMO.OfficeLength.Pixels(240) });
                WordSmartArt smartArt = document.AddSmartArt(WordSmartArtType.BasicProcess);
                while (smartArt.NodeCount < 3) smartArt.AddNode("Step " + smartArt.NodeCount);
                smartArt.ReplaceTexts(new[] { "Plan", "Build", "Ship" });
                document.Save();
            }

            WordDocumentConversionException blocked = Assert.Throws<WordDocumentConversionException>(() =>
                WordDocument.Convert(sourcePath, blockedPath));

            // Without a visual fallback, the chart (with its embedded workbook) and the SmartArt are each listed once as content the DOC would leave out.
            Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, blocked.Reason);
            Assert.True(blocked.Result.Report.HasLoss);
            Assert.Equal(2, blocked.Result.Report.NativeDiagnostics.Count(finding => finding.Code == "word-doc-write-omitted"
                && finding.CompatibilityState == OfficeCompatibilityState.Blocked));
            Assert.False(File.Exists(blockedPath));

            var options = new WordDocumentConversionOptions {
                CompatibilityMode = OfficeCompatibilityMode.PreferVisual,
                VisualFallbackRenderer = document => document.ToImages()
            };
            WordDocumentConversionReport preflight = WordDocument.AnalyzeConversion(sourcePath, visualPath, options);

            Assert.False(File.Exists(visualPath));
            Assert.Contains(preflight.NativeDiagnostics,
                finding => finding.Code == "word-legacy-writer-visual-fallback"
                    && finding.CompatibilityState == OfficeCompatibilityState.Rasterized
                    && finding.FallbackArtifact != null);
            Assert.Contains(preflight.NativeDiagnostics,
                finding => finding.Code == "word-source-carrier-not-embedded"
                    && finding.CompatibilityState == OfficeCompatibilityState.Dropped);

            options.SaveOptions = new WordSaveOptions { MaxOutputBytes = 64 };
            Assert.ThrowsAny<IOException>(() => WordDocument.Convert(sourcePath, visualPath, options));
            Assert.False(File.Exists(visualPath));
            options.SaveOptions = null;

            WordDocumentConversionResult converted = WordDocument.Convert(sourcePath, visualPath, options);

            Assert.Equal(
                preflight.Diagnostics.Select(finding => finding.Code),
                converted.Report.Diagnostics.Select(finding => finding.Code));
            Assert.True(converted.HasLoss);
            using WordDocument legacy = WordDocument.Load(visualPath);
            Assert.Equal(WordFileFormat.Doc, legacy.SourceFormat);
            Assert.NotEmpty(legacy.Images);
            Assert.Empty(legacy.Charts);
            Assert.Empty(legacy.SmartArts);
            Assert.False(legacy.TryGetCompatibilitySourcePayload(out _, out _));
        }

        [Fact]
        public void LegacyDoc_Convert_PreservationOnlyRetainsHashVerifiedOriginalSource() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Recoverable source");
                WordChart chart = document.AddChart(OfficeIMO.OfficeChartType.Pie,
                    new OfficeIMO.OfficeChartData(new[] { "Yes", "No" }, new[] { new OfficeIMO.OfficeSeries("Values", new double[] { 3, 1 }) }),
                    new WordChartOptions { Title = "Preserved chart", Width = OfficeIMO.OfficeLength.Pixels(360), Height = OfficeIMO.OfficeLength.Pixels(200) });
                document.Save();
            }
            byte[] sourceBytes = File.ReadAllBytes(sourcePath);

            WordDocumentConversionResult converted = WordDocument.Convert(
                sourcePath,
                destinationPath,
                new WordDocumentConversionOptions {
                    CompatibilityMode = OfficeCompatibilityMode.PreservationOnly,
                    VisualFallbackRenderer = document => document.ToImages()
                });

            OfficeConversionDiagnostic carrier = Assert.Single(converted.Report.NativeDiagnostics,
                finding => finding.Code == "word-source-carrier-embedded");
            Assert.Equal(OfficeCompatibilityState.EmbeddedSource, carrier.CompatibilityState);
            Assert.False(carrier.RepresentsDataLoss);
            using WordDocument legacy = WordDocument.Load(destinationPath);
            Assert.True(legacy.TryGetCompatibilitySourcePayload(out OfficeCompatibilitySourcePayload? payload, out string? error), error);
            Assert.NotNull(payload);
            Assert.Equal("Word.Docx", payload!.FormatId);
            Assert.Equal(Path.GetFileName(sourcePath), payload.FileName);
            Assert.Equal(OfficeCompatibilityMode.PreservationOnly, payload.Mode);
            Assert.Equal(sourceBytes, payload.ToBytes());
            Assert.Equal(sourceBytes.Length, payload.Length);
        }

        [Fact]
        public void LegacyDoc_Convert_PreservationOnlyRetainsSourceOnNativeLegacyPath() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Native and recoverable");
                document.Save();
            }
            byte[] sourceBytes = File.ReadAllBytes(sourcePath);

            WordDocumentConversionResult converted = WordDocument.Convert(
                sourcePath,
                destinationPath,
                new WordDocumentConversionOptions {
                    CompatibilityMode = OfficeCompatibilityMode.PreservationOnly
                });

            Assert.Contains(converted.Report.NativeDiagnostics,
                finding => finding.Code == "word-source-carrier-embedded"
                    && finding.CompatibilityState == OfficeCompatibilityState.EmbeddedSource);
            using WordDocument legacy = WordDocument.Load(destinationPath);
            Assert.True(legacy.TryGetCompatibilitySourcePayload(out OfficeCompatibilitySourcePayload? payload, out string? error), error);
            Assert.NotNull(payload);
            Assert.Equal(sourceBytes, payload!.ToBytes());
        }

        [Theory]
        [InlineData(OfficeCompatibilityMode.PreferVisual)]
        [InlineData(OfficeCompatibilityMode.PreservationOnly)]
        public void LegacyDoc_Convert_RefusesAPasswordOnTheVisualFallback(OfficeCompatibilityMode mode) {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                WordChart chart = document.AddChart(OfficeIMO.OfficeChartType.Pie,
                    new OfficeIMO.OfficeChartData(new[] { "Complete", "Remaining" }, new[] { new OfficeIMO.OfficeSeries("Values", new double[] { 72, 28 }) }),
                    new WordChartOptions { Title = "Delivery status", Width = OfficeIMO.OfficeLength.Pixels(420), Height = OfficeIMO.OfficeLength.Pixels(240) });
                document.Save();
            }

            WordDocumentConversionException error = Assert.Throws<WordDocumentConversionException>(() =>
                WordDocument.Convert(sourcePath, destinationPath, new WordDocumentConversionOptions {
                    CompatibilityMode = mode,
                    VisualFallbackRenderer = document => document.ToImages(),
                    SaveOptions = new WordSaveOptions { Password = "convert-pass" }
                }));

            Assert.Contains("password", error.Message, StringComparison.OrdinalIgnoreCase);
            Assert.ThrowsAny<ArgumentException>(() =>
                WordDocument.Convert(sourcePath, destinationPath, new WordDocumentConversionOptions {
                    CompatibilityMode = mode,
                    VisualFallbackRenderer = document => document.ToImages(),
                    SaveOptions = new WordSaveOptions { Culture = System.Globalization.CultureInfo.InvariantCulture }
                }));
            Assert.False(File.Exists(destinationPath));
        }

        [Fact]
        public void LegacyDoc_Convert_RefusesTheVisualFallbackForAnEncryptedSource() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            using (WordDocument document = WordDocument.Create()) {
                WordChart chart = document.AddChart(OfficeIMO.OfficeChartType.Pie,
                    new OfficeIMO.OfficeChartData(new[] { "Complete", "Remaining" }, new[] { new OfficeIMO.OfficeSeries("Values", new double[] { 72, 28 }) }),
                    new WordChartOptions { Title = "Delivery status", Width = OfficeIMO.OfficeLength.Pixels(420), Height = OfficeIMO.OfficeLength.Pixels(240) });
                File.WriteAllBytes(sourcePath, document.ToBytes(new WordSaveOptions { Password = "source-pass" }));
            }

            // No SaveOptions.Password: the output inherits the source's password, which the fallback cannot apply.
            WordDocumentConversionException error = Assert.Throws<WordDocumentConversionException>(() =>
                WordDocument.Convert(sourcePath, destinationPath, new WordDocumentConversionOptions {
                    CompatibilityMode = OfficeCompatibilityMode.PreferVisual,
                    VisualFallbackRenderer = document => document.ToImages(),
                    LoadOptions = new WordLoadOptions { Password = "source-pass" }
                }));

            Assert.Contains("password", error.Message, StringComparison.OrdinalIgnoreCase);
            Assert.False(File.Exists(destinationPath));
        }

        [Fact]
        public void LegacyDoc_Convert_RefusesToCarryTheSourceBesideAPassword() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Confidential");
                document.Save();
            }

            WordDocumentConversionException error = Assert.Throws<WordDocumentConversionException>(() =>
                WordDocument.Convert(sourcePath, destinationPath, new WordDocumentConversionOptions {
                    CompatibilityMode = OfficeCompatibilityMode.PreservationOnly,
                    SaveOptions = new WordSaveOptions { Password = "convert-pass" }
                }));

            Assert.Equal(OfficeConversionFailureReason.DestinationFeatureUnsupported, error.Reason);
            Assert.False(File.Exists(destinationPath));
        }

        [Fact]
        public void LegacyDoc_Convert_LegacyToModernPreservationOnlyRetainsImmediateSource() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string legacyPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            string destinationPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Legacy source carrier");
                document.Save();
            }
            WordDocument.Convert(sourcePath, legacyPath).Report.ThrowIfLoss();
            byte[] legacyBytes = File.ReadAllBytes(legacyPath);

            WordDocumentConversionResult converted = WordDocument.Convert(
                legacyPath,
                destinationPath,
                new WordDocumentConversionOptions {
                    CompatibilityMode = OfficeCompatibilityMode.PreservationOnly
                });

            Assert.Contains(converted.Report.NativeDiagnostics,
                finding => finding.Code == "word-source-carrier-embedded"
                    && finding.CompatibilityState == OfficeCompatibilityState.EmbeddedSource);
            using WordDocument modern = WordDocument.Load(destinationPath);
            Assert.True(modern.TryGetCompatibilitySourcePayload(out OfficeCompatibilitySourcePayload? payload, out string? error), error);
            Assert.NotNull(payload);
            Assert.Equal("Word.Doc", payload!.FormatId);
            Assert.Equal(legacyBytes, payload.ToBytes());
        }

        [Fact]
        public void LegacyDoc_Convert_EditableAndVisualModesBlockUnmappedActiveContent() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".doc");
            File.WriteAllBytes(
                sourcePath,
                LegacyDocTestBuilder.CreateSimpleDocWithUnsupportedFeatureStorage("Active legacy source"));

            foreach (OfficeCompatibilityMode mode in new[] {
                         OfficeCompatibilityMode.PreferEditable,
                         OfficeCompatibilityMode.PreferVisual
                     }) {
                string destinationPath = Path.Combine(
                    _directoryWithFiles,
                    Guid.NewGuid().ToString("N") + ".docx");
                var options = new WordDocumentConversionOptions { CompatibilityMode = mode };

                WordDocumentConversionReport analysis = WordDocument.AnalyzeConversion(
                    sourcePath,
                    destinationPath,
                    options);

                Assert.True(analysis.Compatibility.HasBlockedFeatures);
                Assert.True(analysis.Compatibility.HasSecurityImpact);
                Assert.Contains(analysis.Compatibility.Findings,
                    finding => finding.State == OfficeCompatibilityState.Blocked
                        && finding.RepresentsLoss
                        && (finding.Impact & OfficeCompatibilityImpacts.Security) != 0);
                WordDocumentConversionException blocked = Assert.Throws<WordDocumentConversionException>(() =>
                    WordDocument.Convert(sourcePath, destinationPath, options));
                Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, blocked.Reason);
                Assert.False(File.Exists(destinationPath));
            }
        }

        [Fact]
        public void WordConversion_SignedModernSourceIsIncludedInAnalysisAndStructuredFailure() {
            string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".docx");
            string blockedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".dotx");
            string allowedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".dotx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Signed conversion source");
                document.Save();
            }
            AddDigitalSignatureMetadata(sourcePath, CreateSignatureXml());

            WordDocumentConversionReport analysis = WordDocument.AnalyzeConversion(sourcePath, blockedPath);
            Assert.True(analysis.Compatibility.HasSecurityImpact);
            Assert.Contains(analysis.Compatibility.Findings,
                finding => finding.Code == "word-digital-signature-invalidated"
                    && finding.State == OfficeCompatibilityState.Blocked
                    && finding.RepresentsLoss);

            WordDocumentConversionException blocked = Assert.Throws<WordDocumentConversionException>(() =>
                WordDocument.Convert(sourcePath, blockedPath));
            Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, blocked.Reason);
            Assert.False(File.Exists(blockedPath));

            WordDocumentConversionResult allowed = WordDocument.Convert(
                sourcePath,
                allowedPath,
                new WordDocumentConversionOptions {
                    CompatibilityMode = OfficeCompatibilityMode.BestEffort,
                    SaveOptions = new WordSaveOptions {
                        SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup
                    }
                });
            Assert.True(allowed.Report.Compatibility.HasSecurityImpact);
            Assert.Contains(allowed.Report.Compatibility.Findings,
                finding => finding.Code == "word-digital-signature-invalidated"
                    && finding.State == OfficeCompatibilityState.Dropped
                    && finding.RepresentsLoss);
            Assert.True(File.Exists(allowedPath));
        }

        private static void AssertOleCompoundFile(string path) {
            byte[] bytes = File.ReadAllBytes(path);
            Assert.True(bytes.Length > 8);
            Assert.Equal(0xd0, bytes[0]);
            Assert.Equal(0xcf, bytes[1]);
            Assert.Equal(0x11, bytes[2]);
            Assert.Equal(0xe0, bytes[3]);
        }
    }
}
