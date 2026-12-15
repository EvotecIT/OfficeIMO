using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointLegacyPptRoundTripThemeTests {
        private static string AccessibilityFixture => Path.Combine(
            AppContext.BaseDirectory, "Documents", "LegacyPptCorpus",
            "AccessibilityPowerPoint.ppt");

        [Fact]
        public void BinaryImport_DecodesAndProjectsCompleteRoundTripTheme() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(
                AccessibilityFixture);
            int masterIndex = legacy.Masters.ToList().FindIndex(master =>
                master.RoundTripTheme != null);
            Assert.True(masterIndex >= 0);
            LegacyPptRoundTripTheme theme = Assert.IsType<
                LegacyPptRoundTripTheme>(legacy.Masters[masterIndex]
                .RoundTripTheme);

            Assert.False(theme.IsOverride);
            Assert.Equal("Office Theme", theme.Name);
            Assert.Equal("Office", theme.ColorSchemeName);
            Assert.Equal("4BACC6",
                theme.Colors[PowerPointThemeColor.Accent5]);
            Assert.Equal("F79646",
                theme.Colors[PowerPointThemeColor.Accent6]);
            Assert.Equal("0000FF",
                theme.Colors[PowerPointThemeColor.Hyperlink]);
            Assert.Equal("800080",
                theme.Colors[PowerPointThemeColor.FollowedHyperlink]);
            Assert.Equal("Calibri", theme.MajorLatinFont);
            Assert.Equal("Calibri", theme.MinorLatinFont);
            Assert.Contains("<a:fmtScheme", theme.ThemeXml);
            Assert.Contains("<a:clrMap", theme.ColorMappingXml);
            Assert.True(legacy.CreateImportReport().RoundTripThemeCount > 0);

            using PowerPointDocument projected = PowerPointDocument.Load(
                AccessibilityFixture);
            Assert.Equal("4BACC6", projected.GetThemeColor(
                OfficeColorRole.Accent5, masterIndex)?.ToRgbHex());
            Assert.Equal("F79646", projected.GetThemeColor(
                OfficeColorRole.Accent6, masterIndex)?.ToRgbHex());
            Assert.Equal("0000FF", projected.GetThemeColor(
                OfficeColorRole.Hyperlink, masterIndex)?.ToRgbHex());
            Assert.Equal("800080", projected.GetThemeColor(
                OfficeColorRole.FollowedHyperlink, masterIndex)?.ToRgbHex());
            Assert.Equal("Calibri",
                projected.GetThemeFonts(masterIndex).MajorLatin);
            PowerPointPackageFixture.Inspect(projected, savedPackage =>
                Assert.NotNull(savedPackage.PresentationPart!
                    .SlideMasterParts.ElementAt(masterIndex).ThemePart?.Theme?
                    .ThemeElements?.FormatScheme));
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void ImportedMasterThemeEdit_AppendsPreservingIncrementalRecord() {
            LegacyPptDocument original = LegacyPptDocument.Load(
                AccessibilityFixture);
            LegacyPptMaster[] originalMainMasters = original.Masters
                .Where(master => master.IsMainMaster).ToArray();
            int masterIndex = Array.FindIndex(originalMainMasters,
                master => master.RoundTripTheme?.ThemeXml != null);
            Assert.True(masterIndex >= 0);
            LegacyPptMaster originalMaster = originalMainMasters[masterIndex];

            using PowerPointDocument imported = PowerPointDocument.Load(
                AccessibilityFixture);
            imported.ThemeColor(OfficeColorRole.Accent5,
                OfficeColor.Parse("123456"), masterIndex);
            imported.ThemeColor(OfficeColorRole.Accent1,
                OfficeColor.Parse("654321"), masterIndex);
            imported.ThemeLatinFonts("Aptos Display", "Aptos",
                masterIndex);

            PptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] bytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved = LegacyPptDocument.Load(bytes);
            LegacyPptMaster savedMaster = Assert.Single(saved.Masters,
                master => master.MasterId == originalMaster.MasterId);

            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
            Assert.Equal("123456", savedMaster.RoundTripTheme?
                .Colors[PowerPointThemeColor.Accent5]);
            Assert.Equal("654321", savedMaster.RoundTripTheme?
                .Colors[PowerPointThemeColor.Accent1]);
            Assert.Equal("654321", savedMaster.ColorScheme?.Accent1);
            Assert.Equal(originalMaster.ColorScheme?.Background,
                savedMaster.ColorScheme?.Background);
            Assert.Equal(originalMaster.ColorScheme?.Text,
                savedMaster.ColorScheme?.Text);
            Assert.Equal(originalMaster.ColorScheme?.Shadow,
                savedMaster.ColorScheme?.Shadow);
            Assert.Equal(originalMaster.ColorScheme?.TitleText,
                savedMaster.ColorScheme?.TitleText);
            Assert.Equal(originalMaster.ColorScheme?.Fill,
                savedMaster.ColorScheme?.Fill);
            Assert.Equal(originalMaster.ColorScheme?.Accent2,
                savedMaster.ColorScheme?.Accent2);
            Assert.Equal(originalMaster.ColorScheme?.Accent3,
                savedMaster.ColorScheme?.Accent3);
            Assert.Equal("Aptos Display",
                savedMaster.RoundTripTheme?.MajorLatinFont);
            Assert.Equal("Aptos",
                savedMaster.RoundTripTheme?.MinorLatinFont);

            using var stream = new MemoryStream(bytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(stream);
            Assert.Equal("123456", reopened.GetThemeColor(
                OfficeColorRole.Accent5, masterIndex)?.ToRgbHex());
            Assert.Equal("654321", reopened.GetThemeColor(
                OfficeColorRole.Accent1, masterIndex)?.ToRgbHex());
            Assert.Equal("Aptos Display",
                reopened.GetThemeFonts(masterIndex).MajorLatin);
            Assert.Equal("Aptos",
                reopened.GetThemeFonts(masterIndex).MinorLatin);
            Assert.Empty(reopened.ValidateWithSchema());

            IReadOnlyList<byte[]> originalUnrelated =
                ReadUnrelatedThemeChildren(original, originalMaster.PersistId);
            IReadOnlyList<byte[]> savedUnrelated =
                ReadUnrelatedThemeChildren(saved, savedMaster.PersistId);
            Assert.Equal(originalUnrelated.Count, savedUnrelated.Count);
            for (int index = 0; index < originalUnrelated.Count; index++) {
                Assert.True(originalUnrelated[index]
                    .SequenceEqual(savedUnrelated[index]));
            }
        }

        [Fact]
        public void NativeWriter_RoundTripsCompleteDrawingMlThemePackage() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.ThemeNameForAllMasters("OfficeIMO Binary Theme");
            presentation.ThemeColorsForAllMasters(new Dictionary<
                OfficeColorRole, OfficeColor> {
                    [OfficeColorRole.Accent5] = OfficeColor.Parse("102030"),
                    [OfficeColorRole.Accent6] = OfficeColor.Parse("405060"),
                    [OfficeColorRole.Hyperlink] = OfficeColor.Parse("708090"),
                    [OfficeColorRole.FollowedHyperlink] = OfficeColor.Parse("A0B0C0")
                });
            presentation.ThemeLatinFontsForAllMasters(
                "Aptos Display", "Aptos");
            presentation.AddSlide(PowerPointSlideLayoutType.Blank);

            PptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptRoundTripTheme written = Assert.IsType<
                LegacyPptRoundTripTheme>(Assert.Single(
                    LegacyPptDocument.Load(bytes).Masters).RoundTripTheme);

            Assert.Equal("OfficeIMO Binary Theme", written.Name);
            Assert.Equal("102030",
                written.Colors[PowerPointThemeColor.Accent5]);
            Assert.Equal("405060",
                written.Colors[PowerPointThemeColor.Accent6]);
            Assert.Equal("708090",
                written.Colors[PowerPointThemeColor.Hyperlink]);
            Assert.Equal("A0B0C0",
                written.Colors[PowerPointThemeColor.FollowedHyperlink]);
            Assert.Equal("Aptos Display", written.MajorLatinFont);
            Assert.Equal("Aptos", written.MinorLatinFont);
            Assert.Contains("<a:fmtScheme", written.ThemeXml);
            Assert.Contains("<a:clrMap", written.ColorMappingXml);

            using var stream = new MemoryStream(bytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(stream);
            Assert.Equal("102030", reopened.GetThemeColor(
                OfficeColorRole.Accent5)?.ToRgbHex());
            Assert.Equal("405060", reopened.GetThemeColor(
                OfficeColorRole.Accent6)?.ToRgbHex());
            Assert.Equal("708090", reopened.GetThemeColor(
                OfficeColorRole.Hyperlink)?.ToRgbHex());
            Assert.Equal("A0B0C0", reopened.GetThemeColor(
                OfficeColorRole.FollowedHyperlink)?.ToRgbHex());
            Assert.Equal("Aptos Display",
                reopened.GetThemeFonts().MajorLatin);
            Assert.Equal("Aptos", reopened.GetThemeFonts().MinorLatin);
            PowerPointPackageFixture.Inspect(reopened, savedPackage =>
                Assert.NotNull(savedPackage.PresentationPart!
                    .SlideMasterParts.First().ThemePart?.Theme?.ThemeElements?
                    .FormatScheme));
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void BinaryImport_ChargesRoundTripThemesToAggregateBudget() {
            byte[] bytes;
            using (PowerPointDocument presentation =
                   PowerPointDocument.Create()) {
                presentation.AddSlide(PowerPointSlideLayoutType.Blank);
                bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument decoded = LegacyPptDocument.Load(bytes,
                new LegacyPptImportOptions {
                    MaxDecodedStorageBytes = 1
                });

            Assert.DoesNotContain(decoded.Masters, master =>
                master.RoundTripTheme?.ThemeXml != null);
            Assert.Contains(decoded.Diagnostics, diagnostic =>
                diagnostic.Code == "ppt-roundtrip-theme-invalid"
                && diagnostic.Message.Contains("aggregate storage",
                    StringComparison.OrdinalIgnoreCase));
        }

        [Fact]
        public void NativeWriter_RoundTripsSlideThemeOverrideAndColorMapping() {
            byte[] bytes = CreateSlideThemeOverrideBytes(
                accent5: "ABCDEF", accent1: "123456");
            LegacyPptSlide writtenSlide = Assert.Single(
                LegacyPptDocument.Load(bytes).Slides);
            LegacyPptRoundTripTheme written = Assert.IsType<
                LegacyPptRoundTripTheme>(writtenSlide.RoundTripTheme);

            Assert.True(written.IsOverride);
            Assert.Equal("ABCDEF",
                written.Colors[PowerPointThemeColor.Accent5]);
            Assert.Equal("123456", writtenSlide.ColorScheme?.Accent1);
            Assert.False(writtenSlide.FollowsMasterColorScheme);
            Assert.Contains("clrMapOvr", written.ColorMappingXml);

            using var stream = new MemoryStream(bytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(stream);
            A.ThemeOverride projected = PowerPointPackageFixture.ReadThemeOverride(reopened.Slides[0].PartRef);
            Assert.Equal("ABCDEF", projected.ColorScheme!
                .GetFirstChild<A.Accent5Color>()!
                .GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);
            Assert.NotNull(PowerPointPackageFixture.ReadSlideMarkup(reopened.Slides[0])
                .ColorMapOverride?.GetFirstChild<A.MasterColorMapping>());
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedSlideThemeEdit_AppendsPreservingIncrementalRecord() {
            byte[] sourceBytes = CreateSlideThemeOverrideBytes(
                accent5: "ABCDEF", accent1: "123456");
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);
            LegacyPptSlide originalSlide = Assert.Single(original.Slides);

            using var input = new MemoryStream(sourceBytes);
            using PowerPointDocument imported =
                PowerPointDocument.Load(input);
            A.ThemeOverride theme = PowerPointPackageFixture.ReadThemeOverride(imported.Slides[0].PartRef);
            SetThemeOverrideColor<A.Accent5Color>(theme, "5A6B7C");
            SetThemeOverrideColor<A.Accent1Color>(theme, "102938");
            WriteThemeOverride(imported.Slides[0].PartRef, theme);

            PptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            LegacyPptSlide savedSlide = Assert.Single(saved.Slides);

            Assert.Equal("5A6B7C", savedSlide.RoundTripTheme?
                .Colors[PowerPointThemeColor.Accent5]);
            Assert.Equal("102938", savedSlide.RoundTripTheme?
                .Colors[PowerPointThemeColor.Accent1]);
            Assert.Equal("102938", savedSlide.ColorScheme?.Accent1);
            Assert.False(savedSlide.FollowsMasterColorScheme);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
            IReadOnlyList<byte[]> originalUnrelated =
                ReadUnrelatedThemeChildren(original, originalSlide.PersistId);
            IReadOnlyList<byte[]> savedUnrelated =
                ReadUnrelatedThemeChildren(saved, savedSlide.PersistId);
            Assert.Equal(originalUnrelated.Count, savedUnrelated.Count);
            for (int index = 0; index < originalUnrelated.Count; index++) {
                Assert.True(originalUnrelated[index]
                    .SequenceEqual(savedUnrelated[index]));
            }

            using var reopenedInput = new MemoryStream(savedBytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(reopenedInput);
            A.ThemeOverride reopenedTheme = PowerPointPackageFixture.ReadThemeOverride(reopened.Slides[0].PartRef);
            Assert.Equal("5A6B7C", reopenedTheme.ColorScheme!
                .GetFirstChild<A.Accent5Color>()!
                .GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);
            Assert.Equal("102938", reopenedTheme.ColorScheme!
                .GetFirstChild<A.Accent1Color>()!
                .GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedSlideThemeEdit_WithMalformedSlideAtom_IsLossBlocked() {
            byte[] sourceBytes = CreateSlideThemeOverrideBytes(
                accent5: "ABCDEF", accent1: "123456");
            using var input = new MemoryStream(sourceBytes,
                writable: false);
            using PowerPointDocument imported = PowerPointDocument
                .Load(input);
            PowerPointSlide slide = imported.Slides[0];
            Assert.True(imported.LegacyPptProjectionMap!.TryGetSlide(slide,
                out LegacyPptSlideProjection? projection));
            LegacyPptPersistObject persistObject = imported.LegacyPptPackage!
                .PersistObjects[projection!.PersistId];
            LegacyPptRecord record = LegacyPptRecordReader.ReadSingle(
                persistObject.RecordBytes, 0, new LegacyPptImportOptions());
            LegacyPptRecord slideAtom = Assert.Single(record.Children,
                child => child.Type == 0x03EF && child.PayloadLength >= 22);
            System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(
                persistObject.RecordBytes.AsSpan(slideAtom.Offset + 2, 2),
                0x03EE);
            A.ThemeOverride theme = PowerPointPackageFixture.ReadThemeOverride(slide.PartRef);
            SetThemeOverrideColor<A.Accent5Color>(theme, "5A6B7C");
            SetThemeOverrideColor<A.Accent1Color>(theme, "102938");
            WriteThemeOverride(slide.PartRef, theme);

            PptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Code == "ppt-write-import-loss");
        }

        [Fact]
        public void ImportedLayoutThemeEdit_MaterializesIntoAffectedSlides() {
            byte[] sourceBytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                created.AddSlide(PowerPointSlideLayoutType.Blank);
                created.AddSlide(PowerPointSlideLayoutType.Blank);
                sourceBytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);

            using var input = new MemoryStream(sourceBytes);
            using PowerPointDocument imported =
                PowerPointDocument.Load(input);
            PowerPointPartRef layoutPart = PowerPointPackageFixture.LayoutPart(imported.Slides[0]);
            Assert.All(imported.Slides, slide => Assert.Equal(layoutPart, PowerPointPackageFixture.LayoutPart(slide)));
            Assert.True(imported.LegacyPptProjectionMap!
                .IsEditableProjectedLayoutThemePart(
                    layoutPart.Name));
            A.ThemeElements sourceElements = PowerPointPackageFixture.ReadMasterTheme(imported.Slides[0]);
            A.ColorScheme colors = (A.ColorScheme)sourceElements.ColorScheme!
                .CloneNode(true);
            SetThemeColor<A.Accent5Color>(colors, "5A6B7C");
            SetThemeColor<A.Accent1Color>(colors, "102938");
            PowerPointPackageFixture.AddThemeOverride(layoutPart, new A.ThemeOverride(
                colors,
                sourceElements.FontScheme!.CloneNode(true),
                sourceElements.FormatScheme!.CloneNode(true)));

            PptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);

            Assert.Equal(2, saved.Slides.Count);
            Assert.All(saved.Slides, slide => {
                Assert.Equal("5A6B7C", slide.RoundTripTheme?
                    .Colors[PowerPointThemeColor.Accent5]);
                Assert.Equal("102938", slide.ColorScheme?.Accent1);
                Assert.False(slide.FollowsMasterColorScheme);
            });
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            using var reopenedInput = new MemoryStream(savedBytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(reopenedInput);
            Assert.All(reopened.Slides, slide => {
                A.ThemeOverride theme = PowerPointPackageFixture.ReadThemeOverride(slide.PartRef);
                Assert.Equal("5A6B7C", theme.ColorScheme!
                    .GetFirstChild<A.Accent5Color>()!
                    .GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);
                Assert.Equal("102938", theme.ColorScheme!
                    .GetFirstChild<A.Accent1Color>()!
                    .GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);
            });
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void BinaryImport_ReportsMalformedRoundTripThemePackage() {
            LegacyPptDocument source = LegacyPptDocument.Load(
                AccessibilityFixture);
            byte[] document = source.Package.DocumentStream.ToArray();
            int recordOffset = FindRoundTripThemeRecord(document);
            Assert.True(recordOffset >= 0);
            document[recordOffset + 8] = (byte)'Q';
            byte[] malformed = source.Package.RewriteCompoundStreams(
                new Dictionary<string, byte[]> {
                    ["PowerPoint Document"] = document
                });

            LegacyPptDocument decoded = LegacyPptDocument.Load(
                malformed);

            Assert.Contains(decoded.Diagnostics, diagnostic =>
                diagnostic.Code == "ppt-roundtrip-theme-invalid");
            Assert.DoesNotContain(decoded.Masters, master =>
                master.RoundTripTheme?.ThemeXml != null);
        }

        [Fact]
        public void BinaryImport_RejectsRoundTripThemeEntryCountBeforeOpeningEntries() {
            LegacyPptDocument source = LegacyPptDocument.Load(
                AccessibilityFixture);
            byte[] document = source.Package.DocumentStream.ToArray();
            int recordOffset = FindRoundTripThemeRecord(document);
            Assert.True(recordOffset >= 0);
            int payloadLength = ReadInt32(document, recordOffset + 4);
            byte[] oversizedDirectory = CreateThemeArchive(
                entryCount: 65, payloadLength);
            Buffer.BlockCopy(oversizedDirectory, 0, document,
                recordOffset + 8, payloadLength);
            byte[] guarded = source.Package.RewriteCompoundStreams(
                new Dictionary<string, byte[]> {
                    ["PowerPoint Document"] = document
                });

            LegacyPptDocument decoded = LegacyPptDocument.Load(
                guarded);

            Assert.Contains(decoded.Diagnostics, diagnostic =>
                diagnostic.Code == "ppt-roundtrip-theme-invalid"
                && diagnostic.Message.Contains("too many entries",
                    StringComparison.OrdinalIgnoreCase));
        }

        [Fact]
        public void NativeWriter_RoundTripsNotesPageThemeOverride() {
            byte[] bytes = CreateNotesThemeOverrideBytes(
                accent6: "C0FFEE", accent1: "123456",
                background: "203040", text: "Theme-aware speaker note");
            LegacyPptNotesPage notesPage = Assert.IsType<LegacyPptNotesPage>(
                Assert.Single(LegacyPptDocument.Load(bytes).Slides)
                    .NotesPage);
            LegacyPptRoundTripTheme written = Assert.IsType<
                LegacyPptRoundTripTheme>(notesPage.RoundTripTheme);

            Assert.True(written.IsOverride);
            Assert.Equal("C0FFEE",
                written.Colors[PowerPointThemeColor.Accent6]);
            Assert.Equal("123456", notesPage.ColorScheme?.Accent1);
            Assert.False(notesPage.FollowsMasterColorScheme);
            Assert.False(notesPage.FollowsMasterBackground);
            Assert.Equal("203040", Assert.IsType<LegacyPptBackground>(
                notesPage.Background).ForegroundColor);

            using var stream = new MemoryStream(bytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(stream);
            PowerPointPartRef notesPart = NotesPart(reopened.Slides[0]);
            A.ThemeOverride projected = PowerPointPackageFixture.ReadThemeOverride(notesPart);
            Assert.Equal("C0FFEE", projected.ColorScheme!
                .GetFirstChild<A.Accent6Color>()!
                .GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);
            Assert.Equal("203040", ReadNotesMarkup(notesPart).CommonSlideData!.Background!
                .BackgroundProperties!.GetFirstChild<A.SolidFill>()!
                .RgbColorModelHex!.Val!.Value);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedNotesThemeBackgroundAndTextEdit_AppendsPreservingRecord() {
            byte[] sourceBytes = CreateNotesThemeOverrideBytes(
                accent6: "C0FFEE", accent1: "123456",
                background: "203040", text: "Original speaker note");
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);
            LegacyPptNotesPage originalNotes = Assert.IsType<
                LegacyPptNotesPage>(Assert.Single(original.Slides).NotesPage);

            using var input = new MemoryStream(sourceBytes);
            using PowerPointDocument imported =
                PowerPointDocument.Load(input);
            PowerPointSlide slide = imported.Slides[0];
            slide.Notes.Text = "Edited speaker note";
            PowerPointPartRef notesPart = NotesPart(slide);
            A.ThemeOverride theme = PowerPointPackageFixture.ReadThemeOverride(notesPart);
            SetThemeOverrideColor<A.Accent6Color>(theme, "6A7B8C");
            SetThemeOverrideColor<A.Accent1Color>(theme, "102938");
            WriteThemeOverride(notesPart, theme);
            PowerPointPackageFixture.SetBackground(notesPart, new P.Background(
                new P.BackgroundProperties(
                    new A.SolidFill(
                        new A.RgbColorModelHex { Val = "405060" }))));

            PptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            LegacyPptNotesPage savedNotes = Assert.IsType<LegacyPptNotesPage>(
                Assert.Single(saved.Slides).NotesPage);

            Assert.Equal("Edited speaker note", savedNotes.Text);
            Assert.Equal("6A7B8C", savedNotes.RoundTripTheme?
                .Colors[PowerPointThemeColor.Accent6]);
            Assert.Equal("102938", savedNotes.ColorScheme?.Accent1);
            Assert.Equal("405060", Assert.IsType<LegacyPptBackground>(
                savedNotes.Background).ForegroundColor);
            Assert.False(savedNotes.FollowsMasterColorScheme);
            Assert.False(savedNotes.FollowsMasterBackground);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
            IReadOnlyList<byte[]> originalUnrelated =
                ReadUnrelatedNotesChildren(original, originalNotes.PersistId);
            IReadOnlyList<byte[]> savedUnrelated =
                ReadUnrelatedNotesChildren(saved, savedNotes.PersistId);
            Assert.Equal(originalUnrelated.Count, savedUnrelated.Count);
            for (int index = 0; index < originalUnrelated.Count; index++) {
                Assert.True(originalUnrelated[index]
                    .SequenceEqual(savedUnrelated[index]));
            }

            using var reopenedInput = new MemoryStream(savedBytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(reopenedInput);
            Assert.Equal("Edited speaker note", reopened.Slides[0].Notes.Text);
            PowerPointPartRef reopenedNotesPart = NotesPart(reopened.Slides[0]);
            Assert.Equal("6A7B8C", PowerPointPackageFixture.ReadThemeOverride(reopenedNotesPart).ColorScheme!
                .GetFirstChild<A.Accent6Color>()!
                .GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);
            Assert.Equal("405060", ReadNotesMarkup(reopenedNotesPart).CommonSlideData!.Background!.BackgroundProperties!
                .GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        private static byte[] CreateSlideThemeOverrideBytes(string accent5,
            string accent1) {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);
            A.ThemeElements sourceElements = PowerPointPackageFixture.ReadMasterTheme(slide);
            A.ColorScheme colors = (A.ColorScheme)sourceElements.ColorScheme!
                .CloneNode(true);
            SetThemeColor<A.Accent5Color>(colors, accent5);
            SetThemeColor<A.Accent1Color>(colors, accent1);
            PowerPointPackageFixture.AddThemeOverride(slide.PartRef, new A.ThemeOverride(
                colors,
                sourceElements.FontScheme!.CloneNode(true),
                sourceElements.FormatScheme!.CloneNode(true)));
            return presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
        }

        private static byte[] CreateNotesThemeOverrideBytes(string accent6,
            string accent1, string background, string text) {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);
            slide.Notes.Text = text;
            PowerPointPartRef notesPart = NotesPart(slide);
            A.ThemeElements sourceElements = PowerPointPackageFixture.ReadMasterTheme(slide);
            A.ColorScheme colors = (A.ColorScheme)sourceElements.ColorScheme!
                .CloneNode(true);
            SetThemeColor<A.Accent6Color>(colors, accent6);
            SetThemeColor<A.Accent1Color>(colors, accent1);
            PowerPointPackageFixture.AddThemeOverride(notesPart, new A.ThemeOverride(
                colors,
                sourceElements.FontScheme!.CloneNode(true),
                sourceElements.FormatScheme!.CloneNode(true)));
            PowerPointPackageFixture.SetBackground(notesPart, new P.Background(new P.BackgroundProperties(
                    new A.SolidFill(
                        new A.RgbColorModelHex { Val = background }))));
            return presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
        }

        private static PowerPointPartRef NotesPart(PowerPointSlide slide) =>
            slide.PartRef.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType);

        private static P.NotesSlide ReadNotesMarkup(PowerPointPartRef notes) =>
            new(Encoding.UTF8.GetString(notes.Root.OuterXml()));

        private static void WriteThemeOverride(PowerPointPartRef owner, A.ThemeOverride theme) =>
            owner.RelatedPart(PowerPointPartRef.ThemeOverrideRelationshipType).ReplaceBytes(Encoding.UTF8.GetBytes(theme.OuterXml));

        private static void SetThemeOverrideColor<T>(A.ThemeOverride theme,
            string value) where T : OpenXmlCompositeElement {
            T color = Assert.IsType<T>(theme.ColorScheme?
                .GetFirstChild<T>());
            color.RemoveAllChildren();
            color.Append(new A.RgbColorModelHex { Val = value });
        }

        private static void SetThemeColor<T>(A.ColorScheme theme,
            string value) where T : OpenXmlCompositeElement {
            T color = Assert.IsType<T>(theme.GetFirstChild<T>());
            color.RemoveAllChildren();
            color.Append(new A.RgbColorModelHex { Val = value });
        }

        private static IReadOnlyList<byte[]> ReadUnrelatedThemeChildren(
            LegacyPptDocument presentation, uint persistId) {
            LegacyPptPersistObject persistObject =
                presentation.Package.PersistObjects[persistId];
            LegacyPptRecord record = LegacyPptRecordReader.ReadSingle(
                persistObject.RecordBytes, 0, new LegacyPptImportOptions());
            return record.Children.Where(child =>
                    child.Type is not 0x040E and not 0x040F
                    && !(child.Type == 0x07F0 && child.Instance == 1))
                .Select(child => child.CopyRecordBytes()).ToArray();
        }

        private static IReadOnlyList<byte[]> ReadUnrelatedNotesChildren(
            LegacyPptDocument presentation, uint persistId) {
            LegacyPptPersistObject persistObject =
                presentation.Package.PersistObjects[persistId];
            LegacyPptRecord record = LegacyPptRecordReader.ReadSingle(
                persistObject.RecordBytes, 0, new LegacyPptImportOptions());
            return record.Children.Where(child => child.Type != 0x040C
                    && child.Type is not 0x040E and not 0x040F
                    && !(child.Type == 0x07F0 && child.Instance == 1))
                .Select(child => child.CopyRecordBytes()).ToArray();
        }

        private static int FindRoundTripThemeRecord(byte[] document) {
            for (int offset = 0; offset <= document.Length - 12; offset++) {
                if (document[offset] != 0 || document[offset + 1] != 0
                    || document[offset + 2] != 0x0E
                    || document[offset + 3] != 0x04) continue;
                int length = document[offset + 4]
                    | document[offset + 5] << 8
                    | document[offset + 6] << 16
                    | document[offset + 7] << 24;
                if (length > 4 && length <= document.Length - offset - 8
                    && document[offset + 8] == (byte)'P'
                    && document[offset + 9] == (byte)'K') return offset;
            }
            return -1;
        }

        private static byte[] CreateThemeArchive(int entryCount,
            int targetLength) {
            const uint LocalFileHeaderSignature = 0x04034B50U;
            const uint CentralDirectoryHeaderSignature = 0x02014B50U;
            const uint EndOfCentralDirectorySignature = 0x06054B50U;
            using var output = new MemoryStream();
            using (var writer = new BinaryWriter(output,
                       Encoding.UTF8, leaveOpen: true)) {
                writer.Write(LocalFileHeaderSignature);
                writer.Write(new byte[26]);
                int centralDirectoryOffset = checked((int)output.Position);
                for (int index = 0; index < entryCount; index++) {
                    writer.Write(CentralDirectoryHeaderSignature);
                    writer.Write(new byte[42]);
                }
                int centralDirectorySize = checked((int)output.Position)
                    - centralDirectoryOffset;
                writer.Write(EndOfCentralDirectorySignature);
                writer.Write((ushort)0);
                writer.Write((ushort)0);
                writer.Write(checked((ushort)entryCount));
                writer.Write(checked((ushort)entryCount));
                writer.Write(checked((uint)centralDirectorySize));
                writer.Write(checked((uint)centralDirectoryOffset));
                writer.Write((ushort)0);
            }
            byte[] bytes = output.ToArray();
            int commentLength = targetLength - bytes.Length;
            Assert.InRange(commentLength, 0, ushort.MaxValue);
            int endOfCentralDirectory = bytes.Length - 22;
            Array.Resize(ref bytes, targetLength);
            bytes[endOfCentralDirectory + 20] = (byte)commentLength;
            bytes[endOfCentralDirectory + 21] =
                (byte)(commentLength >> 8);
            return bytes;
        }

        private static int ReadInt32(byte[] bytes, int offset) =>
            bytes[offset]
            | bytes[offset + 1] << 8
            | bytes[offset + 2] << 16
            | bytes[offset + 3] << 24;
    }
}
