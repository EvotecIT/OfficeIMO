using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public class PowerPointLegacyPptSoundTests {
        [Fact]
        public void NativeWriter_DeduplicatesAndProjectsTransitionAndActionSound() {
            byte[] wave = CreateWavePayload();
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
                slide.Transition = PowerPointSlideTransition.Fade;
                string soundRelationship = PowerPointPackageFixture.AddAudio(slide, wave);
                AppendFixtureTransitionSound(slide,
                    new P.SoundAction(
                        new P.StartSoundAction(
                            new P.Sound {
                                Embed = soundRelationship,
                                Name = "OfficeIMO Chime"
                            }) { Loop = true }));

                PowerPointAutoShape shape = slide.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
                string hyperlinkRelationship = slide.PartRef.AddExternalHyperlink(new Uri("https://example.com/sound"));
                AppendFixtureSoundAction(shape, new A.HyperlinkOnClick(
                    new A.HyperlinkSound {
                        Embed = soundRelationship,
                        Name = "OfficeIMO Chime"
                    }) { Id = hyperlinkRelationship });

                LegacyPptWritePreflightReport preflight = source.AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptSound sound = Assert.Single(legacy.Sounds);
            Assert.Equal(1U, sound.Id);
            Assert.Equal("OfficeIMO Chime", sound.Name);
            Assert.Equal(".wav", sound.Extension);
            Assert.Equal("audio/wav", sound.ContentType);
            Assert.Equal(wave, sound.DataBytes);
            LegacyPptSlide binarySlide = Assert.Single(legacy.Slides);
            LegacyPptTransition transition = Assert.IsType<LegacyPptTransition>(
                binarySlide.Transition);
            Assert.True(transition.PlaySound);
            Assert.True(transition.LoopSound);
            Assert.False(transition.StopSound);
            Assert.Equal(sound.Id, transition.SoundId);
            LegacyPptInteraction interaction = Assert.Single(binarySlide.Shapes
                .SelectMany(item => item.Interactions));
            Assert.Equal(sound.Id, interaction.SoundIdReference);
            Assert.Equal(1, legacy.CreateImportReport().SoundCount);
            Assert.Equal(1, legacy.CreateImportReport().ImportableSoundCount);
            Assert.DoesNotContain(legacy.Diagnostics, diagnostic =>
                diagnostic.Code.StartsWith("ppt-sound-", StringComparison.Ordinal));

            using var inputStream = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument.Load(inputStream);
            PowerPointSlide projectedSlide = Assert.Single(projected.Slides);
            P.StartSoundAction projectedTransitionSound = Assert.Single(
                PowerPointPackageFixture.ReadSlideMarkup(projectedSlide).Transition!
                    .Descendants<P.StartSoundAction>());
            Assert.True(projectedTransitionSound.Loop?.Value);
            P.Sound projectedSound = Assert.Single(
                projectedTransitionSound.Elements<P.Sound>());
            A.HyperlinkSound projectedActionSound = Assert.Single(
                PowerPointPackageFixture.ReadSlideMarkup(projectedSlide).Descendants<A.HyperlinkSound>());
            Assert.Equal(projectedSound.Embed?.Value,
                projectedActionSound.Embed?.Value);
            Assert.True(projectedSlide.PartRef.TryGetRelationship(projectedSound.Embed!.Value!, out var projectedRelationship));
            Assert.Equal(AudioRelationshipType, projectedRelationship.Type);
            Assert.Equal(wave, projectedRelationship.TargetPart.ReadBytes());
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_AuthorsAndProjectsStopSoundTransition() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
                slide.Transition = PowerPointSlideTransition.Cut;
                AppendFixtureTransitionSound(slide,
                    new P.SoundAction(new P.EndSoundAction()));
                Assert.True(source.AnalyzeLegacyPptWrite().CanWrite);
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptTransition transition = Assert.IsType<LegacyPptTransition>(
                Assert.Single(legacy.Slides).Transition);
            Assert.True(transition.StopSound);
            Assert.False(transition.PlaySound);
            Assert.Equal(0U, transition.SoundId);
            Assert.Empty(legacy.Sounds);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument.Load(input);
            Assert.Single(PowerPointPackageFixture.ReadSlideMarkup(projected.Slides[0]).Transition!
                .Descendants<P.EndSoundAction>());
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_ReadsConsistentAlternateContentTransitionSound() {
            byte[] wave = CreateWavePayload();
            byte[] bytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                slide.Transition = PowerPointSlideTransition.Fade;
                using (var audio = new MemoryStream(wave,
                           writable: false)) {
                    slide.SetTransitionSound(audio, "Alternate chime",
                        loop: true);
                }
                string fallbackRelationship = PowerPointPackageFixture.AddAudio(slide, wave);
                P.Transition authored = PowerPointPackageFixture.ReadSlideMarkup(slide).Transition!;
                var choice = new AlternateContentChoice {
                    Requires = "p14"
                };
                choice.Append(authored.CloneNode(true));
                var fallback = new AlternateContentFallback();
                P.Transition fallbackTransition =
                    (P.Transition)authored.CloneNode(true);
                P.Sound fallbackSound = Assert.Single(fallbackTransition
                    .Descendants<P.Sound>());
                Assert.NotEqual(fallbackSound.Embed?.Value,
                    fallbackRelationship);
                fallbackSound.Embed = fallbackRelationship;
                fallback.Append(fallbackTransition);
                var alternate = new AlternateContent(choice, fallback);
                PowerPointPackageFixture.SetSlideChild(slide, "transition", null);
                InsertFixtureAlternateTransition(slide, alternate);

                LegacyPptWritePreflightReport preflight = source
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                Assert.Empty(source.ValidateWithSchema());
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument binary = LegacyPptDocument.Load(bytes);
            LegacyPptTransition transition = Assert.IsType<
                LegacyPptTransition>(Assert.Single(binary.Slides)
                .Transition);
            Assert.True(transition.PlaySound);
            Assert.True(transition.LoopSound);
            Assert.Equal(wave, Assert.Single(binary.Sounds).DataBytes);
        }

        [Fact]
        public void NativeWriter_RejectsAlternateContentBuiltInSoundMismatch() {
            byte[] wave = CreateWavePayload();
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide(
                PowerPointSlideLayoutType.Blank);
            slide.Transition = PowerPointSlideTransition.Fade;
            using (var audio = new MemoryStream(wave,
                       writable: false)) {
                slide.SetTransitionSound(audio, "Alternate chime");
            }
            P.Transition authored = PowerPointPackageFixture.ReadSlideMarkup(slide).Transition!;
            P.Transition choiceTransition =
                (P.Transition)authored.CloneNode(true);
            Assert.Single(choiceTransition.Descendants<P.Sound>()).BuiltIn =
                true;
            var choice = new AlternateContentChoice { Requires = "p14" };
            choice.Append(choiceTransition);
            var fallback = new AlternateContentFallback();
            fallback.Append(authored.CloneNode(true));
            PowerPointPackageFixture.SetSlideChild(slide, "transition", null);
            InsertFixtureAlternateTransition(slide, new AlternateContent(choice, fallback));
            var importedSound = new LegacyPptSound(7,
                "Alternate chime", ".wav", 104, wave);
            var soundCatalog = new LegacyPptWriter
                .LegacyPptWriterSoundCatalog(new[] { importedSound },
                    soundIdSeed: 7);

            Assert.False(LegacyPptWriter.TryReadTransition(slide,
                soundCatalog, out _, out string? reason));
            Assert.Contains("inconsistent", reason,
                StringComparison.OrdinalIgnoreCase);
            Assert.Empty(source.ValidateWithSchema());
        }

        [Fact]
        public void SoundCatalog_ReusesExistingSoundAtAggregateLimit() {
            byte[] wave = CreateWavePayload();
            var importedSound = new LegacyPptSound(7,
                "OfficeIMO Chime", ".wav", builtInId: null, wave);
            var catalog = new LegacyPptWriter.LegacyPptWriterSoundCatalog(
                new[] { importedSound }, soundIdSeed: 7);
            typeof(LegacyPptWriter.LegacyPptWriterSoundCatalog)
                .GetField("_totalSoundBytes",
                    System.Reflection.BindingFlags.Instance
                    | System.Reflection.BindingFlags.NonPublic)!
                .SetValue(catalog, LegacyPptWriter.MaximumTotalSoundBytes);
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide(
                PowerPointSlideLayoutType.Blank);
            string relationship = PowerPointPackageFixture.AddAudio(slide, wave);
            using var view = OfficeIMO.PowerPoint.LegacyPpt.Internal
                .LegacyPptPackageView.Capture(source);

            Assert.True(catalog.TryGetOrAdd(view.Part(slide.PartRef.Name),
                relationship, "OfficeIMO Chime", builtIn: false,
                out LegacyPptWriter.LegacyPptWriterSound? sound,
                out string? reason), reason);
            Assert.Same(importedSound.DataBytes, sound!.DataBytes);
            Assert.Equal(7U, sound.Id);
        }

        [Fact]
        public void NativeWriter_RejectsInconsistentAlternateContentTransitionSounds() {
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide(
                PowerPointSlideLayoutType.Blank);
            var choice = new AlternateContentChoice { Requires = "p14" };
            choice.Append(new P.Transition(new P.FadeTransition(),
                new P.SoundAction(new P.EndSoundAction())));
            var fallback = new AlternateContentFallback();
            fallback.Append(new P.Transition(new P.FadeTransition()));
            InsertFixtureAlternateTransition(slide, new AlternateContent(choice, fallback));

            Assert.False(LegacyPptWriter.TryReadTransition(slide,
                out _, out string? reason));
            Assert.Contains("inconsistent", reason,
                StringComparison.OrdinalIgnoreCase);
            LegacyPptWritePreflightReport preflight = source
                .AnalyzeLegacyPptWrite();
            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Description.Contains("inconsistent",
                    StringComparison.OrdinalIgnoreCase));
        }

        [Theory]
        [InlineData("effect")]
        [InlineData("speed")]
        [InlineData("duration")]
        [InlineData("advance")]
        [InlineData("missing")]
        public void NativeWriter_RejectsInconsistentAlternateContentTransitionSettings(
            string difference) {
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide(
                PowerPointSlideLayoutType.Blank);
            var choiceTransition = new P.Transition(
                new P.FadeTransition());
            var fallbackTransition = new P.Transition(
                difference == "effect"
                    ? new P.WipeTransition()
                    : new P.FadeTransition());
            switch (difference) {
                case "speed":
                    choiceTransition.Speed = P.TransitionSpeedValues.Slow;
                    fallbackTransition.Speed = P.TransitionSpeedValues.Fast;
                    break;
                case "duration":
                    choiceTransition.Duration = "750";
                    fallbackTransition.Duration = "500";
                    break;
                case "advance":
                    choiceTransition.AdvanceOnClick = true;
                    choiceTransition.AdvanceAfterTime = "1000";
                    fallbackTransition.AdvanceOnClick = false;
                    fallbackTransition.AdvanceAfterTime = "2000";
                    break;
            }
            var choice = new AlternateContentChoice { Requires = "p14" };
            if (difference != "missing") {
                choice.Append(choiceTransition);
            }
            var fallback = new AlternateContentFallback();
            fallback.Append(fallbackTransition);
            InsertFixtureAlternateTransition(slide, new AlternateContent(choice, fallback));

            Assert.False(LegacyPptWriter.TryReadTransition(slide,
                out _, out string? reason));
            Assert.Contains("inconsistent", reason,
                StringComparison.OrdinalIgnoreCase);
            LegacyPptWritePreflightReport preflight = source
                .AnalyzeLegacyPptWrite();
            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Description.Contains("inconsistent",
                    StringComparison.OrdinalIgnoreCase));
        }

        [Fact]
        public void ImportedSoundPresentation_UnrelatedEditPreservesSoundSemantics() {
            byte[] sourceBytes = CreateBinarySoundPresentation();
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                imported.Slides[0].Shapes[0].Left+= OfficeIMO.OfficeLength.Emus(1588);
                LegacyPptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.Contains(preflight.Findings, finding =>
                    finding.Code == "ppt-write-preserved-external-link");
                Assert.False(preflight.CanWrite);
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            LegacyPptSound sound = Assert.Single(saved.Sounds);
            LegacyPptSlide slide = Assert.Single(saved.Slides);
            Assert.Equal(sound.Id, Assert.IsType<LegacyPptTransition>(
                slide.Transition).SoundId);
            Assert.Equal(sound.Id, Assert.Single(slide.Shapes
                .SelectMany(shape => shape.Interactions)).SoundIdReference);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        [Fact]
        public void ImportedTransitionSoundEdit_AppendsSoundAndPatchesReference() {
            byte[] sourceBytes = CreateBinarySoundPresentation();
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);
            byte[] replacement = CreateWavePayload().Concat(new byte[] {
                0x81, 0x82
            }).ToArray();

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointSlide slide = imported.Slides[0];
                string relationship = PowerPointPackageFixture.AddAudio(slide, replacement);
                OfficeXmlNode sound = Assert.Single(slide.PartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "transition")
                    .ContentDescendants(OfficeXmlNamespaces.PresentationML, "snd"));
                sound.SetAttribute(OfficeXmlNamespaces.Relationships, "embed", relationship);
                sound.SetAttribute("name", "Replacement Sound");
                slide.PartRef.MarkEdited();

                LegacyPptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.Contains(preflight.Findings, finding =>
                    finding.Code == "ppt-write-preserved-external-link");
                Assert.False(preflight.CanWrite);
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            Assert.True(saved.Sounds.Count == 2,
                string.Join(" | ", saved.Sounds.Select(sound =>
                    $"{sound.Id}:{sound.Name}:{sound.DataBytes.Length}")));
            LegacyPptSound appended = saved.Sounds.Single(sound =>
                sound.Name == "Replacement Sound");
            Assert.Equal(replacement, appended.DataBytes);
            LegacyPptTransition transition = Assert.IsType<LegacyPptTransition>(
                Assert.Single(saved.Slides).Transition);
            Assert.Equal(appended.Id, transition.SoundId);
            Assert.True(transition.PlaySound);
            Assert.Equal(saved.Sounds.Single(sound => sound.Name == "OfficeIMO Chime").Id,
                Assert.Single(saved.Slides[0].Shapes.SelectMany(shape =>
                    shape.Interactions)).SoundIdReference);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        [Fact]
        public void ImportedShapeActionSoundEdit_AppendsSoundAndPatchesReference() {
            byte[] sourceBytes = CreateBinarySoundPresentation();
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);
            byte[] replacement = CreateWavePayload().Concat(new byte[] {
                0x91, 0x92, 0x93
            }).ToArray();

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointShape shape = imported.Slides[0].Shapes.Single(item =>
                    item.ClickSoundName == "OfficeIMO Chime");
                using var audio = new MemoryStream(replacement, writable: false);
                shape.SetClickSound(audio, "Replacement Click");

                LegacyPptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.Contains(preflight.Findings, finding =>
                    finding.Code == "ppt-write-preserved-external-link");
                Assert.False(preflight.CanWrite);
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            Assert.Equal(2, saved.Sounds.Count);
            LegacyPptSound originalSound = saved.Sounds.Single(sound =>
                sound.Name == "OfficeIMO Chime");
            LegacyPptSound appended = saved.Sounds.Single(sound =>
                sound.Name == "Replacement Click");
            Assert.Equal(replacement, appended.DataBytes);
            LegacyPptSlide slide = Assert.Single(saved.Slides);
            Assert.Equal(originalSound.Id, Assert.IsType<LegacyPptTransition>(
                slide.Transition).SoundId);
            Assert.Equal(appended.Id, Assert.Single(slide.Shapes
                .SelectMany(shape => shape.Interactions)).SoundIdReference);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        [Fact]
        public void ShapeActionSound_ReplacementAndClearReleaseMediaParts() {
            byte[] first = CreateWavePayload();
            byte[] second = first.Concat(new byte[] { 0x31, 0x32 })
                .ToArray();
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000L), OfficeIMO.OfficeLength.Emus(100000L), OfficeIMO.OfficeLength.Emus(800000L), OfficeIMO.OfficeLength.Emus(500000L));
            using (var audio = new MemoryStream(first, writable: false)) {
                shape.SetClickSound(audio, "First click");
            }
            AssertAudioParts(1);

            using (var audio = new MemoryStream(second, writable: false)) {
                shape.SetClickSound(audio, "Second click");
            }

            Assert.Equal("Second click", shape.ClickSoundName);
            Assert.Equal(second, shape.GetClickSoundBytes());
            AssertAudioParts(1);

            shape.ClearClickSound();

            Assert.Null(shape.ClickSoundName);
            AssertAudioParts(0);
            Assert.Empty(presentation.ValidateWithSchema());

            void AssertAudioParts(int expected) {
                using var saved = PresentationDocument.Open(new MemoryStream(presentation.ToBytes()), false);
                Assert.Equal(expected, saved.DataParts.Count());
                SlidePart inspected = Assert.Single(saved.PresentationPart!.SlideParts);
                Assert.Equal(expected, inspected.DataPartReferenceRelationships.OfType<AudioReferenceRelationship>().Count());
            }
        }

        [Fact]
        public void TextContainerReplacementsReleaseDiscardedRunSounds() {
            byte[] wave = CreateWavePayload();
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox cleared = slide.AddTextBox("Clear sound");
            using (var audio = new MemoryStream(wave, writable: false)) {
                cleared.Paragraphs.Single().Runs.Single()
                    .SetClickSound(audio, "Clear sound");
            }
            PowerPointTextBox paragraphReplaced = slide.AddTextBox(
                "Paragraph sound");
            using (var audio = new MemoryStream(wave, writable: false)) {
                paragraphReplaced.Paragraphs.Single().Runs.Single()
                    .SetMouseOverSound(audio, "Paragraph sound");
            }
            PowerPointTableCell cell = slide.AddTable(1,1)
                .GetCell(0, 0);
            cell.Text = "Cell sound";
            using (var audio = new MemoryStream(wave, writable: false)) {
                cell.Runs.Single().SetClickSound(audio, "Cell sound");
            }
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Equal(3, savedPart
                    .DataPartReferenceRelationships
                    .OfType<AudioReferenceRelationship>().Count()));
            Assert.Equal(3, PowerPointPackageFixture.DataPartCount(presentation));

            cleared.Clear();
            paragraphReplaced.Paragraphs.Single().Text =
                "Paragraph replaced";
            cell.Text = "Cell replaced";

            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Empty(savedPart.DataPartReferenceRelationships
                    .OfType<AudioReferenceRelationship>()));
            Assert.Equal(0, PowerPointPackageFixture.DataPartCount(presentation));
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Empty(savedPart.Slide!
                    .Descendants<A.HyperlinkSound>()));
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void RemovingTransitionReleasesItsMediaPart() {
            byte[] wave = CreateWavePayload();
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.Transition = PowerPointSlideTransition.Fade;
            using (var audio = new MemoryStream(wave, writable: false)) {
                slide.SetTransitionSound(audio, "Removed transition");
            }
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Single(savedPart.DataPartReferenceRelationships
                    .OfType<AudioReferenceRelationship>()));
            Assert.Equal(1, PowerPointPackageFixture.DataPartCount(presentation));

            slide.Transition = PowerPointSlideTransition.None;

            Assert.False(slide.HasTransitionSound);
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Empty(savedPart.DataPartReferenceRelationships
                    .OfType<AudioReferenceRelationship>()));
            Assert.Equal(0, PowerPointPackageFixture.DataPartCount(presentation));
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Theory]
        [InlineData("none")]
        [InlineData("replace")]
        [InlineData("stop")]
        [InlineData("clear")]
        public void TransitionSoundMutationsReleaseAllFallbackMedia(
            string mutation) {
            byte[] wave = CreateWavePayload();
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.Transition = PowerPointSlideTransition.Morph;
            using (var audio = new MemoryStream(wave, writable: false)) {
                slide.SetTransitionSound(audio, "Choice sound");
            }
            string fallbackRelationship = PowerPointPackageFixture.AddAudio(slide, wave.Concat(new byte[] { 0x21 }).ToArray());
            const int p = OfficeXmlNamespaces.PresentationML;
            const int mc = OfficeXmlNamespaces.MarkupCompatibility;
            OfficeXmlNode fallback = slide.PartRef.Root.Child(mc, "AlternateContent").Child(mc, "Fallback");
            OfficeXmlNode sound = fallback.Child(p, "transition").Child(p, "sndAc").Child(p, "stSnd").Child(p, "snd");
            Assert.True(sound.Exists);
            sound.SetAttribute(OfficeXmlNamespaces.Relationships, "embed", fallbackRelationship);
            slide.PartRef.MarkEdited();
            PowerPointPackageFixture.InspectSlide(slide, savedPart =>
                Assert.Equal(2, savedPart
                    .DataPartReferenceRelationships
                    .OfType<AudioReferenceRelationship>().Count()));
            Assert.Equal(2, PowerPointPackageFixture.DataPartCount(presentation));

            using var edited = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));
            PowerPointSlide changed = Assert.Single(edited.Slides);
            switch (mutation) {
                case "replace":
                    using (var audio = new MemoryStream(
                               wave.Concat(new byte[] { 0x42 }).ToArray(),
                               writable: false)) {
                        changed.SetTransitionSound(audio,
                            "Replacement sound");
                    }
                    break;
                case "stop":
                    changed.StopTransitionSound();
                    break;
                case "clear":
                    changed.ClearTransitionSound();
                    break;
                default:
                    changed.Transition = PowerPointSlideTransition.None;
                    break;
            }

            int expectedMediaCount = mutation == "replace" ? 1 : 0;
            PowerPointPackageFixture.InspectSlide(changed, savedPart =>
                Assert.Equal(expectedMediaCount, savedPart
                    .DataPartReferenceRelationships
                    .OfType<AudioReferenceRelationship>().Count()));
            Assert.Equal(expectedMediaCount,
                PowerPointPackageFixture.DataPartCount(edited));
            if (mutation == "replace") {
                Assert.Equal("Replacement sound",
                    changed.TransitionSoundName);
            } else if (mutation == "stop") {
                Assert.True(changed.TransitionStopsSound);
            } else {
                Assert.False(changed.HasTransitionSound);
            }
            Assert.Empty(edited.ValidateWithSchema());
        }

        [Fact]
        public void PublicApis_AuthorSoundOnlyTransitionShapeAndTextActions() {
            byte[] wave = CreateWavePayload();
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
                using (var audio = new MemoryStream(wave, writable: false)) {
                    slide.SetTransitionSound(audio, "Shared Sound", loop: true);
                }
                slide.Transition = PowerPointSlideTransition.WheelFourSpokes;
                PowerPointAutoShape shape = slide.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
                using (var audio = new MemoryStream(wave, writable: false)) {
                    shape.SetClickSound(audio, "Shared Sound");
                }
                PowerPointTextBox textBox = slide.AddTextBox("Sound text",                    global::OfficeIMO.OfficeLength.Emus(100000),global::OfficeIMO.OfficeLength.Emus(800000),global::OfficeIMO.OfficeLength.Emus(1600000),global::OfficeIMO.OfficeLength.Emus(500000));
                PowerPointTextRun run = textBox.Paragraphs.Single().Runs.Single();
                using (var audio = new MemoryStream(wave, writable: false)) {
                    run.SetMouseOverSound(audio, "Shared Sound");
                }
                run.SetMouseOverStopsSound(true);

                Assert.Equal("Shared Sound", slide.TransitionSoundName);
                Assert.True(slide.TransitionSoundLoops);
                Assert.Equal(wave, slide.GetTransitionSoundBytes());
                Assert.Equal("Shared Sound", shape.ClickSoundName);
                Assert.Equal(wave, shape.GetClickSoundBytes());
                Assert.Equal("Shared Sound", run.MouseOverSoundName);
                Assert.Equal(wave, run.GetMouseOverSoundBytes());
                LegacyPptWritePreflightReport preflight = source
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptSound sound = Assert.Single(legacy.Sounds);
            LegacyPptSlide binarySlide = Assert.Single(legacy.Slides);
            Assert.Equal(sound.Id, Assert.IsType<LegacyPptTransition>(
                binarySlide.Transition).SoundId);
            LegacyPptInteraction[] interactions = binarySlide.Shapes
                .SelectMany(shape => shape.Interactions.Concat(
                    shape.TextBody.Interactions.Select(item => item.Interaction)))
                .ToArray();
            Assert.Equal(2, interactions.Length);
            Assert.All(interactions, interaction => {
                Assert.Equal(LegacyPptInteractionAction.None, interaction.Action);
                Assert.Equal(sound.Id, interaction.SoundIdReference);
            });
            Assert.Contains(interactions, interaction => interaction.StopsSound);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument.Load(input);
            PowerPointSlide projectedSlide = Assert.Single(projected.Slides);
            Assert.Equal("Shared Sound", projectedSlide.TransitionSoundName);
            Assert.True(projectedSlide.TransitionSoundLoops);
            Assert.Equal(wave, projectedSlide.GetTransitionSoundBytes());
            Assert.Contains(projectedSlide.Shapes,
                item => item.ClickSoundName == "Shared Sound");
            PowerPointTextRun projectedRun = projectedSlide.Shapes
                .OfType<PowerPointTextBox>().Single().Paragraphs.Single()
                .Runs.Single();
            Assert.Equal("Shared Sound", projectedRun.MouseOverSoundName);
            Assert.Equal(wave, projectedRun.GetMouseOverSoundBytes());
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Theory]
        [InlineData("audio/mpeg", ".mp3", false, "WAV or AIFF")]
        [InlineData("audio/wav", ".wav", true, "numeric")]
        public void PptxConversion_BlocksUnrepresentableTransitionSound(
            string contentType, string extension, bool builtIn,
            string expectedReason) {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
            slide.Transition = PowerPointSlideTransition.Fade;
            string relationship = PowerPointPackageFixture.AddAudio(slide, CreateWavePayload(), contentType, extension);
            AppendFixtureTransitionSound(slide, new P.SoundAction(
                new P.StartSoundAction(new P.Sound {
                    Embed = relationship,
                    Name = "Unsupported Sound",
                    BuiltIn = builtIn
                })));

            LegacyPptWriteFinding finding = Assert.Single(
                source.AnalyzeLegacyPptWrite().Findings,
                item => item.Code == "ppt-write-transition");
            Assert.Contains(expectedReason, finding.Description,
                StringComparison.OrdinalIgnoreCase);
        }

        private static byte[] CreateBinarySoundPresentation() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
            slide.Transition = PowerPointSlideTransition.Fade;
            string soundRelationship = PowerPointPackageFixture.AddAudio(slide, CreateWavePayload());
            AppendFixtureTransitionSound(slide, new P.SoundAction(
                new P.StartSoundAction(new P.Sound {
                    Embed = soundRelationship,
                    Name = "OfficeIMO Chime"
                }) { Loop = true }));
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            string hyperlink = slide.PartRef.AddExternalHyperlink(new Uri("https://example.com/sound"));
            AppendFixtureSoundAction(shape, new A.HyperlinkOnClick(
                    new A.HyperlinkSound {
                        Embed = soundRelationship,
                        Name = "OfficeIMO Chime"
                    }) { Id = hyperlink });
            return source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
        }

        private const string AudioRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio";

        private static void AppendFixtureSoundAction(PowerPointShape shape, A.HyperlinkOnClick action) {
            shape.NonVisualDrawingElement(create: false).Append(PowerPointPackageFixture.ReadNode(action));
            shape.OwnerPartRef.MarkEdited();
        }

        private static void AppendFixtureTransitionSound(PowerPointSlide slide, P.SoundAction action) {
            slide.PartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "transition")
                .Append(PowerPointPackageFixture.ReadNode(action));
            slide.PartRef.MarkEdited();
        }

        private static void InsertFixtureAlternateTransition(PowerPointSlide slide, AlternateContent alternate) {
            const int p = OfficeXmlNamespaces.PresentationML;
            OfficeXmlNode root = slide.PartRef.Root;
            root.DeclareNamespace("p14", "http://schemas.microsoft.com/office/powerpoint/2010/main");
            OfficeXmlNode anchor = root.Child(p, "clrMapOvr");
            if (anchor.IsNone) anchor = root.Child(p, "cSld");
            anchor.InsertAfterSelf(PowerPointPackageFixture.ReadNode(alternate));
            slide.PartRef.MarkEdited();
        }

        private static byte[] CreateWavePayload() => new byte[] {
            (byte)'R', (byte)'I', (byte)'F', (byte)'F',
            40, 0, 0, 0,
            (byte)'W', (byte)'A', (byte)'V', (byte)'E',
            (byte)'f', (byte)'m', (byte)'t', (byte)' ',
            16, 0, 0, 0,
            1, 0, 1, 0,
            0x40, 0x1F, 0, 0,
            0x40, 0x1F, 0, 0,
            1, 0, 8, 0,
            (byte)'d', (byte)'a', (byte)'t', (byte)'a',
            4, 0, 0, 0,
            0x80, 0x90, 0x70, 0x80
        };
    }
}
