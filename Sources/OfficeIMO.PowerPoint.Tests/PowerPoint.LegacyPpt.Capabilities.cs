using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointLegacyPptCapabilityTests {
        [Fact]
        public void CapabilityContract_CoversEveryFeatureExactlyOnce() {
            PptFeature[] features = Enum.GetValues(typeof(PptFeature)).Cast<PptFeature>().ToArray();

            Assert.Equal(features.Length, PptCapabilityCatalog.Capabilities.Count);
            Assert.Equal(features.Length, PptCapabilityCatalog.Capabilities.Select(row => row.Feature).Distinct().Count());
            foreach (PptFeature feature in features) {
                Assert.Equal(feature, PptCapabilityCatalog.Get(feature).Feature);
            }
        }

        [Fact]
        public void CapabilityContract_SerializesDeterministicallyWithoutProvisionalStates() {
            string first = PptCapabilityCatalog.ToJson();
            string second = PptCapabilityCatalog.ToJson();

            Assert.Equal(first, second);
            Assert.Contains("\"schemaVersion\":1", first);
            Assert.Contains("\"feature\":\"UnknownRecordsAndStreams\"", first);
            Assert.False(PptCapabilityCatalog.HasRemainingParityWork);
            Assert.Empty(PptCapabilityCatalog.RemainingParityWork);
            Assert.DoesNotContain("Planned", first);
            Assert.Contains("| Preservation | UnknownRecordsAndStreams |",
                PptCapabilityCatalog.ToMarkdown());
        }

        [Fact]
        public void WritePreflight_FindingsReferenceNonNativeCapabilityRows() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.Hidden = true;
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            shape.Fill(OfficeColor.Parse("FF0000"));
            shape.Glow(OfficeColor.Parse("4472C4"), radius: OfficeIMO.OfficeLength.Points(4D));

            PptWritePreflightReport report = presentation.AnalyzeLegacyPptWrite();

            Assert.NotEmpty(report.Findings);
            foreach (PptWriteFinding finding in report.Findings) {
                PptCapability capability = PptCapabilityCatalog.Get(finding.Feature);
                Assert.NotEqual(PptCapabilityState.Native, capability.PptxToBinary);
            }
        }

        [Fact]
        public void WritePreflight_ExposesTypedOmissionsAndStrictAcceptance() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddChart();

            PptWritePreflightReport report = presentation.AnalyzeLegacyPptWrite();
            OfficeConversionReport commonReport = report;

            PptWriteFinding finding = Assert.Single(
                report.Findings,
                item => item.Code == "ppt-write-chart-converted");
            OfficeDiagnostic diagnostic = Assert.Single(
                commonReport.Diagnostics,
                item => item.Code == finding.Code);
            Assert.True(report.HasConversionLoss);
            Assert.True(commonReport.HasLoss);
            Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
            Assert.Equal("OfficeIMO.PowerPoint.LegacyPpt.Writer", diagnostic.Format);
            Assert.Equal($"slide:{finding.SlideIndex!.Value + 1}/shape:{finding.ShapeIndex!.Value + 1}",
                diagnostic.Location);
            Assert.ThrowsAny<OfficeConversionException>(commonReport.ThrowIfLoss);
        }

        [Fact]
        public void CapabilityContract_ReportsNativeRasterAuthoringAndPreservingRoundTrip() {
            PptCapability raster = PptCapabilityCatalog.Get(PptFeature.RasterPictures);

            Assert.Equal(PptCapabilityState.Native, raster.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Preserved, raster.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native, raster.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Native, raster.PptxToBinary);
            Assert.Contains("deduplicates identical payloads", raster.Note);
            Assert.Contains("main, notes, and handout masters", raster.Note);
            Assert.Contains("unused picture-bearing layouts are loss-blocked",
                raster.Note);
            Assert.Contains("protection-lock", raster.Note);

            PptCapability crop = PptCapabilityCatalog.Get(
                PptFeature.PictureCrop);
            Assert.Equal(PptCapabilityState.Native,
                crop.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                crop.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved,
                crop.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native,
                crop.PptxToBinary);
        }

        [Fact]
        public void CapabilityContract_ReportsNativeMetafileAuthoring() {
            PptCapability metafiles = PptCapabilityCatalog.Get(
                PptFeature.MetafilePictures);

            Assert.Equal(PptRepresentability.Native,
                metafiles.Representability);
            Assert.Equal(PptCapabilityState.Native,
                metafiles.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                metafiles.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved,
                metafiles.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native,
                metafiles.PptxToBinary);
            Assert.Contains("placeable-WMF", metafiles.Note);
        }

        [Fact]
        public void CapabilityContract_ReportsNativeClassicShapeAuthoringWithExplicitGaps() {
            PptCapability autoShapes = PptCapabilityCatalog.Get(
                PptFeature.AutoShapes);
            PptCapability connectors = PptCapabilityCatalog.Get(
                PptFeature.Connectors);
            PptCapability groups = PptCapabilityCatalog.Get(
                PptFeature.Groups);
            PptCapability transforms = PptCapabilityCatalog.Get(
                PptFeature.ShapeTransforms);
            PptCapability styles = PptCapabilityCatalog.Get(
                PptFeature.ShapeStyles);
            PptCapability effects = PptCapabilityCatalog.Get(
                PptFeature.ShapeEffects);

            Assert.Equal(PptCapabilityState.Native,
                autoShapes.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Blocked,
                autoShapes.PptxToBinary);
            Assert.Contains("canonical classic preset families",
                autoShapes.Note);
            Assert.Equal(PptCapabilityState.Native,
                connectors.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Blocked,
                connectors.PptxToBinary);
            Assert.Contains("Fresh or edited attachment rules",
                connectors.Note);
            Assert.Equal(PptRepresentability.Native,
                groups.Representability);
            Assert.Equal(PptCapabilityState.Native,
                groups.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                groups.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved,
                groups.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native,
                groups.PptxToBinary);
            Assert.Contains("child anchors", groups.Note);
            Assert.Contains("Imported reparenting", groups.Note);
            Assert.Equal(PptCapabilityState.Native,
                transforms.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Native,
                transforms.PptxToBinary);
            Assert.Contains("child transform edits",
                transforms.Note);
            Assert.Equal(PptCapabilityState.Native,
                styles.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Blocked,
                styles.PptxToBinary);
            Assert.Contains("per-shape hidden state", styles.Note);
            Assert.Equal(PptCapabilityState.Native,
                effects.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Blocked,
                effects.PptxToBinary);
            Assert.Contains("one RGB outer shadow", effects.Note);
        }

        [Fact]
        public void CapabilityContract_ReportsExplicitStaticChartConversion() {
            PptCapability charts = PptCapabilityCatalog.Get(
                PptFeature.Charts);

            Assert.Equal(PptRepresentability.Approximation,
                charts.Representability);
            Assert.Equal(PptCapabilityState.Preserved,
                charts.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Converted,
                charts.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved,
                charts.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Converted,
                charts.PptxToBinary);
            Assert.Contains("ppt-write-chart-converted", charts.Note);
        }

        [Fact]
        public void CapabilityContract_ReportsNativeEditableTables() {
            PptCapability tables = PptCapabilityCatalog.Get(
                PptFeature.Tables);

            Assert.Equal(PptRepresentability.Native,
                tables.Representability);
            Assert.Equal(PptCapabilityState.Native,
                tables.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                tables.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Native,
                tables.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native,
                tables.PptxToBinary);
            Assert.Contains("native editable OfficeArt table groups", tables.Note);
        }

        [Fact]
        public void CapabilityContract_ReportsExplicitStaticSmartArtConversion() {
            PptCapability smartArt = PptCapabilityCatalog.Get(
                PptFeature.SmartArt);

            Assert.Equal(PptRepresentability.Approximation,
                smartArt.Representability);
            Assert.Equal(PptCapabilityState.Preserved,
                smartArt.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Converted,
                smartArt.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved,
                smartArt.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Converted,
                smartArt.PptxToBinary);
            Assert.Contains("ppt-write-smartart-converted", smartArt.Note);
        }

        [Fact]
        public void CapabilityContract_ReportsAccessibilityImportAndPreservingRoundTrip() {
            PptCapability accessibility = PptCapabilityCatalog.Get(
                PptFeature.AccessibilityMetadata);

            Assert.Equal(PptCapabilityState.Native, accessibility.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native, accessibility.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native, accessibility.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Native, accessibility.PptxToBinary);
            Assert.Contains("explicitly loss-blocked", accessibility.Note);
        }

        [Fact]
        public void CapabilityContract_ReportsCompletedTextLanes() {
            foreach (PptFeature feature in new[] {
                         PptFeature.PlainText,
                         PptFeature.BulletsAndNumbering
                     }) {
                PptCapability capability =
                    PptCapabilityCatalog.Get(feature);
                Assert.Equal(PptCapabilityState.Native,
                    capability.ImportToEditableModel);
                Assert.Equal(PptCapabilityState.Native,
                    capability.NewBinaryWrite);
                Assert.Equal(PptCapabilityState.Native,
                    capability.BinaryRoundTrip);
                Assert.Equal(PptCapabilityState.Native,
                    capability.PptxToBinary);
            }

            foreach (PptFeature feature in new[] {
                         PptFeature.RichText,
                         PptFeature.ParagraphFormatting
                     }) {
                PptCapability capability =
                    PptCapabilityCatalog.Get(feature);
                Assert.Equal(PptCapabilityState.Native,
                    capability.ImportToEditableModel);
                Assert.Equal(PptCapabilityState.Native,
                    capability.NewBinaryWrite);
                Assert.Equal(PptCapabilityState.Preserved,
                    capability.BinaryRoundTrip);
                Assert.Equal(PptCapabilityState.Native,
                    capability.PptxToBinary);
            }
            PptCapability richText = PptCapabilityCatalog.Get(
                PptFeature.RichText);
            Assert.Contains("primary and alternate language LCIDs",
                richText.Note);
            Assert.Contains("paragraph-end markers", richText.Note);

            PptCapability autoFit = PptCapabilityCatalog.Get(
                PptFeature.TextAutoFit);
            Assert.Equal(PptCapabilityState.Native,
                autoFit.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                autoFit.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Native,
                autoFit.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Blocked,
                autoFit.PptxToBinary);
            Assert.Contains("normal autofit", autoFit.Note);
        }

        [Fact]
        public void CapabilityContract_ReportsNativeClassicInteractions() {
            foreach (PptFeature feature in new[] {
                         PptFeature.Hyperlinks,
                         PptFeature.Actions
                     }) {
                PptCapability capability =
                    PptCapabilityCatalog.Get(feature);
                Assert.Equal(PptCapabilityState.Native,
                    capability.ImportToEditableModel);
                Assert.Equal(PptCapabilityState.Native,
                    capability.NewBinaryWrite);
                Assert.Equal(PptCapabilityState.Preserved,
                    capability.BinaryRoundTrip);
                Assert.Equal(PptCapabilityState.Blocked,
                    capability.PptxToBinary);
                Assert.Contains("loss-blocked", capability.Note);
            }
        }

        [Fact]
        public void CapabilityContract_ReportsNativeLayoutHintsAndMaterializedConversion() {
            PptCapability layouts = PptCapabilityCatalog.Get(PptFeature.Layouts);

            Assert.Equal(PptCapabilityState.Native, layouts.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native, layouts.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved, layouts.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Converted, layouts.PptxToBinary);
            Assert.Contains("master-shape visibility maps to schema-valid root attributes and native inheritance flags",
                layouts.Note);
            Assert.Contains("newly added supported layout shapes and placeholders append native OfficeArt shape containers",
                layouts.Note);
            Assert.Contains("explicitly loss-blocked", layouts.Note);

            PptCapability placeholders = PptCapabilityCatalog.Get(
                PptFeature.Placeholders);
            Assert.Equal(PptCapabilityState.Native, placeholders.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native, placeholders.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved, placeholders.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native, placeholders.PptxToBinary);
            Assert.Contains("addition, and removal edits on imported slide and main-, title-, notes-, or handout-master placeholders",
                placeholders.Note);
        }

        [Fact]
        public void CapabilityContract_ReportsCompleteDrawingMlThemeConversion() {
            PptCapability themes = PptCapabilityCatalog.Get(
                PptFeature.Themes);

            Assert.Equal(PptCapabilityState.Native,
                themes.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                themes.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved,
                themes.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native,
                themes.PptxToBinary);
            Assert.Contains("all twelve colors", themes.Note);
            Assert.Contains("Imported main-, title-, notes-, and handout-master theme edits plus edits to existing imported slide and notes-page theme overrides",
                themes.Note);
            Assert.Contains("Ordinary imported layout theme overrides materialize into every affected slide",
                themes.Note);
        }

        [Fact]
        public void CapabilityContract_ReportsOlePropertySetParity() {
            PptCapability builtIn = PptCapabilityCatalog.Get(
                PptFeature.BuiltInProperties);
            PptCapability custom = PptCapabilityCatalog.Get(
                PptFeature.CustomProperties);

            Assert.Equal(PptCapabilityState.Native,
                builtIn.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                builtIn.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved,
                builtIn.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native,
                builtIn.PptxToBinary);
            Assert.Equal(PptCapabilityState.Native,
                custom.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                custom.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved,
                custom.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native,
                custom.PptxToBinary);
            Assert.Contains("loss-blocked", builtIn.Note);
            Assert.Contains("byte-preserved", custom.Note);
        }

        [Fact]
        public void CapabilityContract_ReportsBinaryEncryptionParity() {
            PptCapability encryption = PptCapabilityCatalog.Get(
                PptFeature.Encryption);

            Assert.Equal(PptCapabilityState.Native,
                encryption.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                encryption.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Native,
                encryption.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native,
                encryption.PptxToBinary);
            Assert.Contains("EncryptedSummary", encryption.Note);
            Assert.Contains("40 through 128 bits", encryption.Note);
            Assert.Contains("legacy interoperability", encryption.Note);
        }

        [Fact]
        public void CapabilityContract_ReportsPreservingMainMasterShapeEdits() {
            PptCapability masters = PptCapabilityCatalog.Get(
                PptFeature.Masters);

            Assert.Equal(PptCapabilityState.Preserved,
                masters.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native,
                masters.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                masters.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Blocked,
                masters.PptxToBinary);
            Assert.Contains("Imported main-, title-, notes-, and handout-master position, size, and structurally plain text edits",
                masters.Note);
            Assert.Contains("Binary title masters map to exact named layout parts",
                masters.Note);
            Assert.Contains("parent-master-shape visibility edits",
                masters.Note);
        }

        [Fact]
        public void CapabilityContract_ReportsPreservingMasterBackgroundEdits() {
            PptCapability backgrounds = PptCapabilityCatalog.Get(
                PptFeature.Backgrounds);

            Assert.Equal(PptCapabilityState.Native,
                backgrounds.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                backgrounds.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved,
                backgrounds.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Blocked,
                backgrounds.PptxToBinary);
            Assert.Contains("Supported imported slide, notes-page, main-, title-, notes-, and handout-master background edits",
                backgrounds.Note);
            Assert.Contains("ordinary PPTX-layout background edits materialize into every affected imported slide",
                backgrounds.Note);
            Assert.Contains("centered-path, and shape-path gradients",
                backgrounds.Note);
            Assert.Contains("linearly interpolated gradient-stop opacity",
                backgrounds.Note);
            Assert.Contains("picture backgrounds", backgrounds.Note);
            Assert.Contains("deduplicate identical payloads",
                backgrounds.Note);
            Assert.Contains("balance existing BLIP reference counts",
                backgrounds.Note);
        }

        [Fact]
        public void CapabilityContract_FinalizesRichNotesAndUnknownPreservation() {
            PptCapability richNotes = PptCapabilityCatalog.Get(
                PptFeature.RichNotes);
            Assert.Equal(PptCapabilityState.Native,
                richNotes.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Blocked,
                richNotes.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved,
                richNotes.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Blocked,
                richNotes.PptxToBinary);

            PptCapability unknown = PptCapabilityCatalog.Get(
                PptFeature.UnknownRecordsAndStreams);
            Assert.Equal(PptCapabilityState.Preserved,
                unknown.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Blocked,
                unknown.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved,
                unknown.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Blocked,
                unknown.PptxToBinary);
            Assert.Contains("explicitly loss-blocked", unknown.Note);
        }

        [Fact]
        public void CapabilityContract_ReportsHeaderFooterConversionAndPreservingEdits() {
            PptCapability capability = PptCapabilityCatalog.Get(
                PptFeature.HeadersAndFooters);

            Assert.Equal(PptCapabilityState.Native,
                capability.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                capability.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Preserved,
                capability.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native,
                capability.PptxToBinary);
        }

        [Fact]
        public void CapabilityContract_SeparatesClassicAndModernComments() {
            PptCapability classic = PptCapabilityCatalog.Get(
                PptFeature.Comments);
            Assert.Equal(PptCapabilityState.Native,
                classic.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                classic.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Native,
                classic.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Native,
                classic.PptxToBinary);

            PptCapability modern = PptCapabilityCatalog.Get(
                PptFeature.ModernComments);
            Assert.Equal(PptRepresentability.NotRepresentable,
                modern.Representability);
            Assert.Equal(PptCapabilityState.Blocked,
                modern.PptxToBinary);
        }

        [Fact]
        public void CapabilityContract_ReportsNativeClassicAndBlockedModernTransitions() {
            PptCapability transitions = PptCapabilityCatalog.Get(
                PptFeature.Transitions);

            Assert.Equal(PptCapabilityState.Native,
                transitions.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                transitions.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Native,
                transitions.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Blocked,
                transitions.PptxToBinary);

            PptCapability sounds = PptCapabilityCatalog.Get(
                PptFeature.TransitionAndActionSounds);
            Assert.Equal(PptCapabilityState.Native,
                sounds.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                sounds.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Native,
                sounds.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Blocked,
                sounds.PptxToBinary);
        }

        [Fact]
        public void CapabilityContract_ReportsNativeClassicAndBlockedModernAnimations() {
            PptCapability animations = PptCapabilityCatalog.Get(
                PptFeature.Animations);

            Assert.Equal(PptCapabilityState.Native,
                animations.ImportToEditableModel);
            Assert.Equal(PptCapabilityState.Native,
                animations.NewBinaryWrite);
            Assert.Equal(PptCapabilityState.Native,
                animations.BinaryRoundTrip);
            Assert.Equal(PptCapabilityState.Blocked,
                animations.PptxToBinary);
            Assert.Contains("visibility-set scaffold", animations.Note,
                StringComparison.Ordinal);
            Assert.Contains("group-child animation edits", animations.Note,
                StringComparison.Ordinal);
        }
    }
}
