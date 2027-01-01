using System.Buffers.Binary;
using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        [Fact]
        public void NeutralReader_DecodesMicrosoftTextSpecialInfoRuns() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(
                FixturePath);
            LegacyPptTextBody[] bodies = legacy.Slides
                .SelectMany(slide => slide.Shapes)
                .Select(shape => shape.TextBody)
                .Where(body => body.HasTextSpecialInfoRecord)
                .ToArray();

            Assert.NotEmpty(bodies);
            Assert.DoesNotContain(bodies,
                body => body.IsTextSpecialInfoTruncated);
            Assert.Contains(bodies.SelectMany(body => body.LanguageRuns),
                run => run.Language == "pl-PL");
            Assert.DoesNotContain(legacy.Diagnostics, diagnostic =>
                diagnostic.Code == "ppt-text-special-info-truncated");
        }

        [Fact]
        public void NativeWriter_AuthorsProjectsAndPreservesTextLanguages() {
            byte[] bytes;
            using (PowerPointDocument presentation =
                   PowerPointDocument.Create()) {
                PowerPointTextBox textBox = presentation.AddSlide(
                        PowerPointSlideLayoutType.Blank)
                    .AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(360),global::OfficeIMO.OfficeLength.Points(120));
                P.Shape shape = PowerPointPackageFixture.ReadShapeMarkup(textBox);
                shape.TextBody = new P.TextBody(
                    new A.BodyProperties(),
                    new A.ListStyle(),
                    new A.Paragraph(
                        new A.Run(
                            new A.RunProperties {
                                Language = "en-US",
                                AlternativeLanguage = "fr-FR"
                            },
                            new A.Text("English ")),
                        new A.Run(
                            new A.RunProperties { Language = "pl-PL" },
                            new A.Text("Polski")),
                        new A.EndParagraphRunProperties {
                            Language = "de-DE"
                        }),
                    new A.Paragraph(
                        new A.Run(
                            new A.RunProperties { NoProof = true },
                            new A.Text("Unproofed")),
                        new A.EndParagraphRunProperties {
                            NoProof = true
                        }));
                PowerPointPackageFixture.WriteShapeMarkup(textBox, shape);

                PptWritePreflightReport preflight = presentation
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptTextBody textBody = Assert.Single(Assert.Single(
                LegacyPptDocument.Load(bytes).Slides).Shapes).TextBody;
            Assert.Equal("English Polski\nUnproofed", textBody.Text);
            Assert.True(textBody.HasTextSpecialInfoRecord);
            Assert.False(textBody.IsTextSpecialInfoTruncated);
            Assert.False(textBody.HasUnprojectedTextSpecialInfo);
            Assert.Collection(textBody.LanguageRuns,
                run => {
                    Assert.Equal(0, run.Start);
                    Assert.Equal(8, run.Length);
                    Assert.Equal((ushort)0x0409, run.LanguageId);
                    Assert.Equal("en-US", run.Language);
                    Assert.Equal((ushort)0x040C,
                        run.AlternativeLanguageId);
                    Assert.Equal("fr-FR", run.AlternativeLanguage);
                },
                run => {
                    Assert.Equal(8, run.Start);
                    Assert.Equal(6, run.Length);
                    Assert.Equal((ushort)0x0415, run.LanguageId);
                    Assert.Equal("pl-PL", run.Language);
                },
                run => {
                    Assert.Equal(14, run.Start);
                    Assert.Equal(1, run.Length);
                    Assert.Equal((ushort)0x0407, run.LanguageId);
                    Assert.Equal("de-DE", run.Language);
                },
                run => {
                    Assert.Equal(15, run.Start);
                    Assert.Equal(10, run.Length);
                    Assert.Equal((ushort)0x0400, run.LanguageId);
                    Assert.True(run.NoProof);
                });

            using var stream = new MemoryStream(bytes, writable: false);
            using PowerPointDocument reopened = PowerPointDocument
                .Load(stream);
            P.Shape projected = PowerPointPackageFixture.ReadShapeMarkup(Assert.Single(
                reopened.Slides[0].TextBoxes));
            A.Paragraph[] paragraphs = projected.TextBody!
                .Elements<A.Paragraph>().ToArray();
            A.Run[] firstRuns = paragraphs[0].Elements<A.Run>().ToArray();
            Assert.Equal("en-US",
                firstRuns[0].RunProperties!.Language!.Value);
            Assert.Equal("fr-FR", firstRuns[0].RunProperties!
                .AlternativeLanguage!.Value);
            Assert.Equal("pl-PL",
                firstRuns[1].RunProperties!.Language!.Value);
            Assert.Equal("de-DE", paragraphs[0]
                .GetFirstChild<A.EndParagraphRunProperties>()!
                .Language!.Value);
            Assert.True(paragraphs[1].Elements<A.Run>().Single()
                .RunProperties!.NoProof!.Value);
            Assert.True(paragraphs[1]
                .GetFirstChild<A.EndParagraphRunProperties>()!
                .NoProof!.Value);
            Assert.Empty(reopened.ValidateWithSchema());
            Assert.Equal(bytes,
                reopened.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void NativeWriter_PreservesTrailingEmptyParagraphLanguage() {
            byte[] bytes;
            using (PowerPointDocument presentation =
                       PowerPointDocument.Create()) {
                PowerPointTextBox textBox = presentation.AddSlide(
                        PowerPointSlideLayoutType.Blank)
                    .AddTextBox("A",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(60));
                P.Shape shape = PowerPointPackageFixture.ReadShapeMarkup(textBox);
                shape.TextBody = new P.TextBody(
                    new A.BodyProperties(),
                    new A.ListStyle(),
                    new A.Paragraph(
                        new A.Run(
                            new A.RunProperties { Language = "en-US" },
                            new A.Text("A")),
                        new A.EndParagraphRunProperties {
                            Language = "en-US"
                        }),
                    new A.Paragraph(
                        new A.EndParagraphRunProperties {
                            Language = "pl-PL"
                        }));
                PowerPointPackageFixture.WriteShapeMarkup(textBox, shape);

                PptWritePreflightReport preflight = presentation
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptTextBody binary = Assert.Single(Assert.Single(
                LegacyPptDocument.Load(bytes).Slides).Shapes).TextBody;
            Assert.Equal("A\n", binary.Text);
            Assert.False(binary.IsTextSpecialInfoTruncated);
            Assert.Collection(binary.LanguageRuns,
                run => {
                    Assert.Equal(0, run.Start);
                    Assert.Equal(2, run.Length);
                    Assert.Equal("en-US", run.Language);
                },
                run => {
                    Assert.Equal(2, run.Start);
                    Assert.Equal(1, run.Length);
                    Assert.Equal("pl-PL", run.Language);
                });

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument reopened = PowerPointDocument
                .Load(input);
            A.Paragraph[] paragraphs = PowerPointPackageFixture.ReadShapeMarkup(Assert.Single(
                    reopened.Slides[0].TextBoxes)).TextBody!
                .Elements<A.Paragraph>().ToArray();
            Assert.Equal(2, paragraphs.Length);
            Assert.Equal("pl-PL", paragraphs[1]
                .GetFirstChild<A.EndParagraphRunProperties>()!
                .Language!.Value);
            Assert.Empty(reopened.ValidateWithSchema());
            Assert.Equal(bytes,
                reopened.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ImportedTextLanguageAndLengthEdit_UsesIncrementalSpecialInfoRewrite() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument
                       .Create()) {
                source.AddSlide(PowerPointSlideLayoutType.Blank)
                    .AddTextBox("Editable language",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(60))
                    .Language("en-US");
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes,
                       writable: false))
            using (PowerPointDocument imported = PowerPointDocument
                       .Load(input)) {
                PowerPointTextBox textBox = Assert.Single(
                    imported.Slides[0].TextBoxes);
                PowerPointTextRun run = Assert.Single(textBox.Paragraphs[0]
                    .Runs);
                Assert.Equal("en-US", run.Language);
                run.Language = "pl-PL";
                run.Text += "!";

                PptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(
                savedBytes);
            LegacyPptTextBody savedText = Assert.Single(Assert.Single(
                saved.Slides).Shapes).TextBody;
            Assert.Equal("Editable language!", savedText.Text);
            Assert.Collection(savedText.LanguageRuns,
                run => {
                    Assert.Equal(18, run.Length);
                    Assert.Equal("pl-PL", run.Language);
                },
                run => {
                    Assert.Equal(18, run.Start);
                    Assert.Equal(1, run.Length);
                    Assert.Equal("en-US", run.Language);
                });
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            using var reopenedInput = new MemoryStream(savedBytes,
                writable: false);
            using PowerPointDocument reopened = PowerPointDocument
                .Load(reopenedInput);
            PowerPointTextBox reopenedText = Assert.Single(
                reopened.Slides[0].TextBoxes);
            Assert.Equal("pl-PL", Assert.Single(reopenedText.Paragraphs[0]
                .Runs).Language);
            P.Shape reopenedShape = PowerPointPackageFixture.ReadShapeMarkup(reopenedText);
            Assert.Equal("en-US", reopenedShape.TextBody!
                .Elements<A.Paragraph>().Single()
                .GetFirstChild<A.EndParagraphRunProperties>()!
                .Language!.Value);
            Assert.Equal(savedBytes,
                reopened.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Theory]
        [InlineData("en")]
        [InlineData("en-001")]
        public void NativeWriter_BlocksTextLanguageWithoutClassicLcid(
            string language) {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointTextBox textBox = presentation.AddSlide(
                    PowerPointSlideLayoutType.Blank)
                .AddTextBox("Neutral language",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(60));
            Assert.Single(textBox.Paragraphs[0].Runs).Language = language;

            PptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            PptWriteFinding finding = Assert.Single(
                preflight.Findings, item =>
                    item.Code == "ppt-write-rich-text");
            Assert.Contains("no classic PowerPoint LCID mapping",
                finding.Description);
        }

        [Fact]
        public void TextSpecialInfoCodec_RejectsCustomAndTransientLcids() {
            Assert.True(LegacyPptTextSpecialInfoCodec
                .IsPersistableLanguageId(0x0409));
            Assert.False(LegacyPptTextSpecialInfoCodec
                .IsPersistableLanguageId(0x1000));
            for (int languageId = 0x2000; languageId <= 0x4C00;
                 languageId += 0x0400) {
                Assert.False(LegacyPptTextSpecialInfoCodec
                    .IsPersistableLanguageId(languageId));
            }
        }

        [Fact]
        public void ImportedUnsupportedTextSpecialInfo_StaysWithEdits() {
            byte[] generatedBytes;
            using (PowerPointDocument source = PowerPointDocument
                       .Create()) {
                PowerPointTextBox textBox = source.AddSlide(
                        PowerPointSlideLayoutType.Blank)
                    .AddTextBox("Preserve grammar",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(60));
                textBox.Language("en-US");
                P.Shape shape = PowerPointPackageFixture.ReadShapeMarkup(textBox);
                shape.TextBody!.Descendants<A.RunProperties>().Single()
                    .SpellingError = true;
                shape.TextBody.Elements<A.Paragraph>().Single()
                    .GetFirstChild<A.EndParagraphRunProperties>()!
                    .SpellingError = true;
                PowerPointPackageFixture.WriteShapeMarkup(textBox, shape);
                generatedBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument generated = LegacyPptDocument.Load(
                generatedBytes);
            LegacyPptShape generatedShape = Assert.Single(Assert.Single(
                generated.Slides).Shapes);
            LegacyPptRecord shapeContainer = LegacyPptRecordReader.ReadSingle(
                generated.Package.DocumentStream,
                checked((int)generatedShape.RecordOffset),
                new LegacyPptImportOptions());
            LegacyPptRecord specialInfo = Assert.Single(shapeContainer
                .DescendantsAndSelf(), record => record.Type == 0x0FAA);
            Assert.Equal(3U, specialInfo.ReadUInt32(4));
            byte[] documentStream = (byte[])generated.Package.DocumentStream
                .Clone();
            BinaryPrimitives.WriteUInt16LittleEndian(documentStream.AsSpan(
                specialInfo.PayloadOffset + 8, 2), 0x0005);
            byte[] sourceBytes = generated.Package.RewriteCompoundStreams(
                new Dictionary<string, byte[]> {
                    ["PowerPoint Document"] = documentStream
                });

            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);
            LegacyPptTextBody originalText = Assert.Single(Assert.Single(
                original.Slides).Shapes).TextBody;
            Assert.True(originalText.HasUnprojectedTextSpecialInfo);
            Assert.Contains(original.Diagnostics, diagnostic =>
                diagnostic.Code == "ppt-text-special-info-partial"
                && diagnostic.Severity
                    == OfficeDiagnosticSeverity.Information);

            byte[] movedBytes;
            using (var input = new MemoryStream(sourceBytes,
                       writable: false))
            using (PowerPointDocument imported = PowerPointDocument
                       .Load(input)) {
                Assert.Single(imported.Slides[0].TextBoxes).Left += OfficeIMO.OfficeLength.Emus(15875);
                PptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                movedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument moved = LegacyPptDocument.Load(
                movedBytes);
            Assert.True(Assert.Single(Assert.Single(moved.Slides).Shapes)
                .TextBody.HasUnprojectedTextSpecialInfo);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                moved.Package.UserEdits.Count);
            Assert.True(moved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            using var rewriteInput = new MemoryStream(sourceBytes,
                writable: false);
            using PowerPointDocument rewrite = PowerPointDocument
                .Load(rewriteInput);
            Assert.Single(Assert.Single(rewrite.Slides[0].TextBoxes)
                .Paragraphs[0].Runs).Language = "pl-PL";
            LegacyPptTextBody rewritten = Assert.Single(Assert.Single(LegacyPptDocument.Load(
                rewrite.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt })).Slides).Shapes).TextBody;
            Assert.Equal("pl-PL", rewritten.LanguageRuns[0].Language);
            Assert.Equal(originalText.LanguageRuns.Sum(run => run.Length), rewritten.LanguageRuns.Sum(run => run.Length));
            Assert.True(rewritten.LanguageRuns[0].SpellingError);
            Assert.True(rewritten.HasUnprojectedTextSpecialInfo);

            // The same words again drop the spelling error that the model knows, but not the grammar error that it does not.
            using PowerPointDocument again = PowerPointDocument.Load(new MemoryStream(sourceBytes, writable: false));
            PowerPointParagraph paragraph = again.Slides[0].TextBoxes.Single().Paragraphs[0];
            paragraph.Text = "Preserve grammar";
            paragraph.Runs[0].Bold = true;
            LegacyPptTextBody reassigned = LegacyPptDocument.Load(again.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }))
                .Slides.Single().Shapes.Single().TextBody;
            Assert.Equal(originalText.LanguageRuns.Sum(run => run.Length), reassigned.LanguageRuns.Sum(run => run.Length));
            Assert.True(reassigned.LanguageRuns[0].HasUnprojectedInformation);
        }

        [Fact]
        public void TextSpecialInfoReader_DecodesLcidRunsAndFlagsUnknownMetadata() {
            byte[] payload = {
                0x01, 0x00, 0x00, 0x00,
                0x02, 0x00, 0x00, 0x00,
                0x09, 0x04,
                0x02, 0x00, 0x00, 0x00,
                0x07, 0x00, 0x00, 0x00,
                0x05, 0x00,
                0x15, 0x04,
                0x0C, 0x04
            };
            var record = new LegacyPptRecord(payload, 0, 0, 0, 0x0FAA,
                0, payload.Length);

            LegacyPptTextBody result = LegacyPptTextSpecialInfoCodec.Apply(
                LegacyPptTextBody.Plain("AB"), record);

            Assert.True(result.HasTextSpecialInfoRecord);
            Assert.False(result.IsTextSpecialInfoTruncated);
            Assert.True(result.HasUnprojectedTextSpecialInfo);
            Assert.Collection(result.LanguageRuns,
                run => {
                    Assert.Equal("en-US", run.Language);
                    Assert.False(run.HasUnprojectedInformation);
                },
                run => {
                    Assert.Equal("pl-PL", run.Language);
                    Assert.Equal("fr-FR", run.AlternativeLanguage);
                    Assert.True(run.SpellingError);
                    Assert.False(run.NeedsRecheck);
                    Assert.True(run.HasUnprojectedInformation);
                });
        }

        [Fact]
        public void TextSpecialInfoReader_UsesRawTextCountPlusImplicitTerminator() {
            byte[] validPayload = {
                0x03, 0x00, 0x00, 0x00,
                0x02, 0x00, 0x00, 0x00,
                0x09, 0x04
            };
            var validRecord = new LegacyPptRecord(validPayload, 0, 0, 0,
                0x0FAA, 0, validPayload.Length);

            LegacyPptTextBody valid = LegacyPptTextSpecialInfoCodec.Apply(
                LegacyPptTextBody.Plain("A"), validRecord,
                rawCharacterCount: 2);

            Assert.False(valid.IsTextSpecialInfoTruncated);
            Assert.True(valid.HasUnprojectedTextSpecialInfo);
            Assert.Equal(3, Assert.Single(valid.LanguageRuns).Length);

            byte[] shortPayload = {
                0x02, 0x00, 0x00, 0x00,
                0x02, 0x00, 0x00, 0x00,
                0x09, 0x04
            };
            var shortRecord = new LegacyPptRecord(shortPayload, 0, 0, 0,
                0x0FAA, 0, shortPayload.Length);

            LegacyPptTextBody truncated = LegacyPptTextSpecialInfoCodec.Apply(
                LegacyPptTextBody.Plain("A"), shortRecord,
                rawCharacterCount: 2);

            Assert.True(truncated.IsTextSpecialInfoTruncated);
        }

        [Fact]
        public void TextSpecialInfoReader_LossGatesMixedZeroAndTransientLcids() {
            byte[] mixedPayload = {
                0x01, 0x00, 0x00, 0x00,
                0x02, 0x00, 0x00, 0x00,
                0x00, 0x00,
                0x01, 0x00, 0x00, 0x00,
                0x02, 0x00, 0x00, 0x00,
                0x09, 0x04
            };
            var mixedRecord = new LegacyPptRecord(mixedPayload, 0, 0, 0,
                0x0FAA, 0, mixedPayload.Length);

            LegacyPptTextBody mixed = LegacyPptTextSpecialInfoCodec.Apply(
                LegacyPptTextBody.Plain("A"), mixedRecord);

            Assert.False(mixed.IsTextSpecialInfoTruncated);
            Assert.True(mixed.HasUnprojectedTextSpecialInfo);
            Assert.Equal((ushort)0, mixed.LanguageRuns[0].LanguageId);
            Assert.Equal("en-US", mixed.LanguageRuns[1].Language);

            byte[] transientPayload = {
                0x01, 0x00, 0x00, 0x00,
                0x02, 0x00, 0x00, 0x00,
                0x00, 0x20
            };
            var transientRecord = new LegacyPptRecord(transientPayload, 0,
                0, 0, 0x0FAA, 0, transientPayload.Length);

            LegacyPptTextBody transient = LegacyPptTextSpecialInfoCodec.Apply(
                LegacyPptTextBody.Plain(string.Empty), transientRecord);

            Assert.False(transient.IsTextSpecialInfoTruncated);
            Assert.True(transient.HasUnprojectedTextSpecialInfo);
            LegacyPptTextLanguageRun transientRun = Assert.Single(
                transient.LanguageRuns);
            Assert.Equal((ushort)0x2000, transientRun.LanguageId);
            Assert.Null(transientRun.Language);
            Assert.True(transientRun.HasUnprojectedInformation);
        }
    }
}
