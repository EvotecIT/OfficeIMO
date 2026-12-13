namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessReportPrintTests {
        private static AccessDocument Load(string file) =>
            AccessDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", file));

        private static byte[] Save(AccessDocument document) {
            using var stream = new MemoryStream();
            document.Save(stream);
            return stream.ToArray();
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb, "Application/objects-jet4.mdb")]
        [InlineData(AccessFileFormat.Accdb, "Application/objects-ace12.accdb")]
        public void AuthoredMarginsMatchDesktopRecordsAndSurviveLayoutEdits(AccessFileFormat format, string fixture) {
            using var desktop = Load(fixture);
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var design = new AccessDesign("Items", 5000, 800).PageMargins(360, 360, 360, 360)
                .Label("Title", "Items", 100, 100, 1200, 360);
            Assert.Throws<ArgumentException>(() => model.Forms.Add("Invalid", design));
            var report = model.Reports.Add("Listing", design);
            static byte[] Record(AccessDesigner host) =>
                host.Definition!.Properties.Single(p => p.NativeCode == 189).Payload.GetBytes();
            Assert.Equal(Record(desktop.Reports.Single()), Record(report));
            Assert.Throws<NotSupportedException>(() => report.ReadPageSettings());
            using (model.BeginUpdate()) {
                report.EditLayout(edit => edit.PageMargins(200, 300, 400, 500));
                Assert.Equal(300, report.ReadPageSettings(11908, 16840).TopMarginTwips);
            }
            Assert.Equal(Record(desktop.Reports.Single()), Record(report));
            report.EditLayout(edit => edit.PageMargins(200, 300, 400, 500));
            report.EditLayout(edit => edit.Label("Extra", "More", 1600, 100, 1200, 360));
            report.Width = Twips(4800);
            using var saved = AccessDocument.Load(new MemoryStream(Save(model)));
            var copy = saved.Reports.Single();
            var sheet = copy.ReadPageSettings(11908, 16840);
            Assert.Equal((200, 300, 400, 500), (sheet.LeftMarginTwips, sheet.TopMarginTwips, sheet.RightMarginTwips, sheet.BottomMarginTwips));
            Assert.Null(sheet.Columns);
            Assert.Throws<ArgumentOutOfRangeException>(() => copy.ReadPageSettings(600, 16840));
            Assert.Contains(copy.Definition!.Children.Single().Children, c => c.Name == "Extra");
            var section = Assert.Single(copy.CreateUnboundReportPage(sheet).Sections);
            Assert.Equal((200, 300), (section.LeftTwips, section.TopTwips));
        }

        [Theory]
        [InlineData(AccessFileFormat.Mdb)]
        [InlineData(AccessFileFormat.Accdb)]
        public void AddingMarginsRetainsBothEarlyAndLateReportEvents(AccessFileFormat format) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var report = model.Reports.Add("Listing", new AccessDesign("Items").Label("Title", "Items", 0, 0, 1200, 360));
            var macro = model.Macros.Add("Review", AccessMacroAction.StopMacro);
            report.BindMacro(AccessEventKind.Open, macro);
            report.BindMacro(AccessEventKind.Load, macro);
            Assert.Throws<ArgumentOutOfRangeException>(() => report.EditLayout(edit => edit.PageMargins(0, -1, 0, 0)));
            Assert.Throws<NotSupportedException>(() => report.ReadPageSettings(11908, 16840));
            report.EditLayout(edit => edit.PageMargins(0, 180, 240, 300));
            using var saved = AccessDocument.Load(new MemoryStream(Save(model)));
            var copy = saved.Reports.Single();
            Assert.Equal(180, copy.ReadPageSettings(11908, 16840).TopMarginTwips);
            Assert.Empty(saved.ValidateDesignerEvents());
            var bindings = copy.Definition!.EventBindings;
            Assert.Equal(new[] { AccessEventKind.Open, AccessEventKind.Load }, bindings.Select(b => b.Kind));
            Assert.All(bindings, b => Assert.Equal("Review", b.Expression));
        }

        private static AccessReportPageSettings Labels(int width = 5000, int height = 1800) =>
            new AccessReportPageSettings(11908, 16840, 400, 480, 500, 520,
                new AccessReportColumns(2, AccessReportColumnOrder.DownThenAcross, 300, 120, width, height));

        [Theory]
        [InlineData("Application/objects-jet4.mdb", true)]
        [InlineData("Application/objects-ace12.accdb", false)]
        public void OrientationUpdatesOnlyTheTwoPrinterHeadersAndRestoresBothStreams(string file, bool split) {
            using var document = Load(file);
            var host = Assert.Single(document.Reports);
            var before = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            var original = host.ReadPageSettings();
            host.SetPageOrientation(OfficePageOrientation.Portrait);
            Assert.False(document.IsModified);
            Assert.Throws<ArgumentOutOfRangeException>(() => host.SetPageOrientation((OfficePageOrientation)99));
            Assert.Throws<InvalidOperationException>(() => document.Forms[0].SetPageOrientation(OfficePageOrientation.Landscape));
            Assert.Throws<OperationCanceledException>(() => host.SetPageOrientation(OfficePageOrientation.Landscape,
                new System.Threading.CancellationToken(true)));
            using (document.BeginUpdate()) {
                host.SetPageOrientation(OfficePageOrientation.Landscape);
                Assert.Equal(original.HeightTwips, host.ReadPageSettings().WidthTwips);
            }
            Assert.False(document.IsModified);
            Assert.Equal(original.WidthTwips, host.ReadPageSettings().WidthTwips);

            host.SetPageOrientation(OfficePageOrientation.Landscape);
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var saved = Assert.Single(copy.Reports);
            var page = saved.ReadPageSettings();
            Assert.Equal((16840, 11908), (page.WidthTwips, page.HeightTwips));
            Assert.Equal(10414, saved.CreateUnboundReportPage(page).Sections.Last().TopTwips);
            var changes = new List<string>();
            foreach (var stream in copy.ApplicationStreams) {
                var old = before[stream.Path];
                var current = stream.Payload.GetBytes();
                Assert.Equal(old.Length, current.Length);
                for (int i = 0; i < old.Length; i++) {
                    if (old[i] == current[i]) continue;
                    Assert.Equal(1, old[i]);
                    Assert.Equal(2, current[i]);
                    changes.Add(stream.Path);
                }
            }
            Assert.Equal(2, changes.Count);
            Assert.Equal(split ? 2 : 1, changes.Distinct().Count());
            Assert.Equal(split, changes.Any(path => path.EndsWith("/BlobDelta", StringComparison.Ordinal)));
            saved.SetPageOrientation(OfficePageOrientation.Portrait);
            using var restored = AccessDocument.Load(new MemoryStream(Save(copy)));
            Assert.Equal(before.Count, restored.ApplicationStreams.Count);
            foreach (var stream in restored.ApplicationStreams) Assert.Equal(before[stream.Path], stream.Payload.GetBytes());
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        public void PaperSizeKeepsOrientationAndUpdatesBothFormNames(string file) {
            using var document = Load(file);
            var report = Assert.Single(document.Reports);
            report.SetPaperSize(AccessPaperSize.A4);
            Assert.False(document.IsModified);
            Assert.Throws<ArgumentOutOfRangeException>(() => report.SetPaperSize((AccessPaperSize)48));
            Assert.Throws<OperationCanceledException>(() => report.SetPaperSize(AccessPaperSize.Legal, new CancellationToken(true)));
            using (document.BeginUpdate()) {
                report.SetPaperSize(AccessPaperSize.A3);
                Assert.Equal(23811, report.ReadPageSettings().HeightTwips);
            }
            Assert.Equal(16840, report.ReadPageSettings().HeightTwips);
            report.SetPageOrientation(OfficePageOrientation.Landscape);
            report.SetPaperSize(AccessPaperSize.Letter);
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var saved = Assert.Single(copy.Reports);
            var page = saved.ReadPageSettings();
            Assert.Equal((15840, 12240), (page.WidthTwips, page.HeightTwips));
            Assert.Equal(10746, saved.CreateUnboundReportPage(page).Sections.Last().TopTwips);
            var modes = saved.Definition!.Properties.Where(p => p.NativeCode is 190 or 679).ToArray();
            Assert.Equal(2, modes.Length);
            foreach (var mode in modes) {
                bool wide = mode.NativeCode == 679;
                var encoding = wide ? System.Text.Encoding.Unicode : System.Text.Encoding.ASCII;
                var bytes = mode.Payload.GetBytes();
                Assert.Equal(1, bytes[wide ? 78 : 46]);
                Assert.Equal("Letter", encoding.GetString(bytes, wide ? 102 : 70, wide ? 64 : 32).Split('\0')[0]);
            }
            saved.SetPaperSize(AccessPaperSize.A4);
            Assert.Equal(11908, saved.ReadPageSettings().HeightTwips);
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        public void UnrecognizedUnicodePrinterFormRejectsTheEntirePaperChange(string file) {
            var bytes = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", file));
            using var source = AccessDocument.Load(new MemoryStream(bytes));
            var mode = Assert.Single(source.Reports[0].Definition!.Properties, p => p.NativeCode == 679);
            var prefix = mode.Payload.GetBytes().AsSpan(0, 108);
            int start = bytes.AsSpan().IndexOf(prefix);
            Assert.True(start >= 0);
            Assert.Equal(start, bytes.AsSpan().LastIndexOf(prefix));
            bytes[start + 102] = (byte)'X';
            using var document = AccessDocument.Load(new MemoryStream(bytes));
            var report = document.Reports[0];
            Assert.Equal(11908, report.ReadPageSettings().WidthTwips);
            Assert.Throws<NotSupportedException>(() => report.SetPaperSize(AccessPaperSize.Letter));
            Assert.False(document.IsModified);
            Assert.Equal(bytes, Save(document));
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        public void OrientationCannotClipTheSavedLayout(string file) {
            using var document = Load(file);
            var host = Assert.Single(document.Reports);
            host.Sections[AccessSection.Detail].Height = Twips(10000);
            var before = Save(document);
            Assert.Throws<ArgumentException>(() => host.SetPageOrientation(OfficePageOrientation.Landscape));
            Assert.Throws<ArgumentException>(() => host.SetPaperSize(AccessPaperSize.A6));
            Assert.Equal(before, Save(document));
            Assert.Equal(16840, host.ReadPageSettings().HeightTwips);
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        public void DesktopReportDimensionsRespectSavedPaperAndRetainControlCoordinates(string file) {
            using var document = Load(file);
            var report = Assert.Single(document.Reports);
            var original = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            var paper = report.ReadPageSettings();
            var width = paper.WidthTwips - paper.LeftMarginTwips - paper.RightMarginTwips;
            var height = paper.HeightTwips - paper.TopMarginTwips - paper.BottomMarginTwips - 2 * 1134;
            Assert.Throws<ArgumentException>(() => report.Width = Twips(width + 1));
            Assert.Throws<ArgumentException>(() => report.Sections[AccessSection.Detail].Height = Twips(height + 1));
            Assert.Throws<ArgumentOutOfRangeException>(() => report.Width = Twips(4099));
            Assert.Throws<ArgumentOutOfRangeException>(() => report.Sections[AccessSection.Detail].Height = Twips(499));
            Assert.False(document.IsModified);
            using (document.BeginUpdate()) {
                report.Width = Twips(width);
                report.Sections[AccessSection.Detail].Height = Twips(height);
                Assert.Throws<ArgumentException>(() => report.Sections[AccessSection.PageFooter].Height = Twips(1135));
            }
            Assert.False(document.IsModified);
            report.Width = Twips(4100);
            report.Sections[AccessSection.Detail].Height = Twips(500);
            report.Sections[AccessSection.PageHeader].Height = Twips(720);
            report.Sections[AccessSection.PageFooter].Height = Twips(900);
            using var reopened = AccessDocument.Load(new MemoryStream(Save(document)));
            var saved = Assert.Single(reopened.Reports);
            Assert.Equal(4100, saved.Definition!.WidthTwips);
            var page = saved.CreateUnboundReportPage(saved.ReadPageSettings());
            Assert.Equal(new[] { 720, 500, 900 }, page.Sections.Select(p => p.HeightTwips));
            Assert.Equal(new[] { 360, 1080, 15580 }, page.Sections.Select(p => p.TopTwips));
            Assert.Equal(original.Count, reopened.ApplicationStreams.Count);
            foreach (var stream in reopened.ApplicationStreams)
                if (stream.Path != saved.StoragePath + "Blob")
                    Assert.Equal(original[stream.Path], stream.Payload.GetBytes());
            saved.Width = Twips(6994);
            saved.Sections[AccessSection.Detail].Height = Twips(5952);
            saved.Sections[AccessSection.PageHeader].Height = Twips(1134);
            saved.Sections[AccessSection.PageFooter].Height = Twips(1134);
            foreach (var stream in reopened.ApplicationStreams)
                Assert.Equal(original[stream.Path], stream.Payload.GetBytes());
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        public void DesktopLabelsCannotCrossSavedColumnEdges(string file) {
            using var document = Load(file);
            var report = Assert.Single(document.Reports);
            report.SetPageSettings(Labels());
            var original = Save(document);
            Assert.Throws<ArgumentException>(() => report.Controls["Label0"].Bounds = Bounds(1001, 1400, 4000, 400));
            Assert.Throws<ArgumentException>(() => report.Controls["Label0"].Bounds = Bounds(1000, 1401, 4000, 400));
            Assert.Equal(original, Save(document));
            report.Controls["Label0"].Bounds = Bounds(1000, 1400, 4000, 400);
            using var reopened = AccessDocument.Load(new MemoryStream(Save(document)));
            var saved = Assert.Single(reopened.Reports);
            Assert.Equal(2, saved.ReadPageSettings().Columns!.Count);
            var label = saved.Definition!.Children.Single(n => n.Name == "Detail").Children.Single();
            Assert.Equal(1000, label.LeftTwips);
            Assert.Equal(1400, label.TopTwips);
            saved.Width = Twips(5000);
            saved.SetPageSettings(new AccessReportPageSettings(11908, 16840, 400, 480, 500, 520,
                new AccessReportColumns(2, AccessReportColumnOrder.AcrossThenDown, columnSpacing: Twips(300))));
            saved.Width = Twips(5354);
            Assert.Throws<ArgumentException>(() => saved.Width = Twips(5355));
            Assert.Equal(5354, saved.Definition!.WidthTwips);
        }

        [Theory]
        [InlineData("Designer/designer-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        [InlineData("Application/objects-jet4.mdb")]
        public void SavedLabelSheetsChangeOnlyPrintFieldsAndCanReturnToSingleColumn(string file) {
            using var document = Load(file);
            var report = Assert.Single(document.Reports);
            var initial = report.ReadPageSettings();
            var streams = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            report.SetPageSettings(initial);
            Assert.False(document.IsModified);
            using (document.BeginUpdate()) {
                report.SetPageSettings(Labels());
                Assert.Equal(2, report.ReadPageSettings().Columns!.Count);
            }
            Assert.Null(report.ReadPageSettings().Columns);
            Assert.Equal(360, report.ReadPageSettings().TopMarginTwips);
            report.SetPageSettings(Labels());
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var saved = Assert.Single(copy.Reports);
            var paper = saved.ReadPageSettings();
            Assert.Equal((11908, 16840), (paper.WidthTwips, paper.HeightTwips));
            Assert.Equal((400, 480, 500, 520), (paper.LeftMarginTwips, paper.TopMarginTwips, paper.RightMarginTwips, paper.BottomMarginTwips));
            var columns = Assert.IsType<AccessReportColumns>(paper.Columns);
            Assert.Equal((2, AccessReportColumnOrder.DownThenAcross, 300, 120),
                (columns.Count, columns.Order, columns.ColumnSpacingTwips, columns.RowSpacingTwips));
            Assert.Equal(5000, columns.ItemWidthTwips);
            Assert.Equal(1800, columns.ItemHeightTwips);
            Assert.Equal(streams.Count, copy.ApplicationStreams.Count);
            foreach (var stream in copy.ApplicationStreams) {
                var expected = streams[stream.Path];
                if (stream.Path == saved.StoragePath + "Blob") {
                    // Locate the original PrtMip independently of the reader's offsets.
                    var original = PrintBytes(360, 360, 360, 360, 0, 7200, 4320, 1, 1, 360, 0, 1953, 1, 1);
                    var replacement = PrintBytes(400, 480, 500, 520, 0, 5000, 1800, 0, 2, 300, 120, 1954, 1, 1);
                    int start = Assert.Single(Enumerable.Range(0, expected.Length - original.Length + 1),
                        i => expected[i] == original[0] && expected.Skip(i).Take(original.Length).SequenceEqual(original));
                    replacement.CopyTo(expected, start);
                }
                Assert.Equal(expected, stream.Payload.GetBytes());
            }
            saved.SetPageSettings(initial);
            using var reset = AccessDocument.Load(new MemoryStream(Save(copy)));
            var restored = reset.Reports[0].ReadPageSettings();
            Assert.Null(restored.Columns);
            Assert.Equal((360, 360, 360, 360), (restored.LeftMarginTwips, restored.TopMarginTwips, restored.RightMarginTwips, restored.BottomMarginTwips));
        }

        private static byte[] PrintBytes(params int[] values) {
            using var bytes = new MemoryStream();
            using var writer = new BinaryWriter(bytes);
            foreach (int value in values) writer.Write(value);
            return bytes.ToArray();
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void BoundJetOrientationKeepsTheClassAndConstrainsLaterGeometry(bool withClass) {
            using var document = Load("Designer/designer-jet4.mdb");
            var report = document.Reports["BoundReport"];
            if (withClass) {
                report.CodeBehind("Private Sub Label0_Click()\r\n' Keep this event\r\nEnd Sub\r\n" +
                    "Private Sub Report_Open(Cancel As Integer)\r\nCancel = -1\r\nEnd Sub\r\n");
                report.SetEventBinding(AccessEventKind.Open, "[Event Procedure]");
                report.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Label0");
            }
            var before = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            var source = withClass ? document.GetVbaProject().GetModule("Report_BoundReport").Source : null;
            using (document.BeginUpdate()) {
                report.SetPageOrientation(OfficePageOrientation.Landscape);
                Assert.Equal(11908, report.ReadPageSettings().HeightTwips);
                report.SetPaperSize(AccessPaperSize.Legal);
                Assert.Equal(20160, report.ReadPageSettings().WidthTwips);
            }
            Assert.Equal(16840, report.ReadPageSettings().HeightTwips);
            report.SetPageOrientation(OfficePageOrientation.Landscape);
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var changed = copy.Reports["BoundReport"];
            var settings = changed.ReadPageSettings();
            Assert.Equal((16840, 11908), (settings.WidthTwips, settings.HeightTwips));
            Assert.Equal("Contacts", changed.Definition!.RecordSource);
            var label = changed.Definition.Children.Single(n => n.Name == "Detail").Children.Single();
            if (withClass) {
                Assert.Equal(source, copy.GetVbaProject().GetModule("Report_BoundReport").Source);
                Assert.Equal("[Event Procedure]", Assert.Single(label.EventBindings).Expression);
            } else Assert.Empty(label.EventBindings);

            var landscape = Save(copy);
            Assert.Throws<ArgumentException>(() => changed.Sections[AccessSection.Detail].Height = Twips(11000));
            Assert.Throws<ArgumentException>(() => changed.Width = Twips(16121));
            Assert.Equal(landscape, Save(copy));
            changed.SetPageOrientation(OfficePageOrientation.Portrait);
            using var restored = AccessDocument.Load(new MemoryStream(Save(copy)));
            Assert.Equal(before.Count, restored.ApplicationStreams.Count);
            foreach (var stream in restored.ApplicationStreams) Assert.Equal(before[stream.Path], stream.Payload.GetBytes());
        }

        [Fact]
        public void BoundJetOrientationRejectsUnqualifiedHandlerBodiesWithoutChangingTheReport() {
            using var document = Load("Designer/designer-jet4.mdb");
            var report = document.Reports["BoundReport"];
            report.CodeBehind("Private Sub Label0_Click()\r\nDim count As Long\r\nEnd Sub\r\n");
            report.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Label0");
            var before = Save(document);
            Assert.Throws<NotSupportedException>(() => report.SetPageOrientation(OfficePageOrientation.Landscape));
            Assert.Equal(before, Save(document));
        }

        [Fact]
        public void PrintEditsRejectClippingAndPreserveEventClassesAcrossChanges() {
            using var document = Load("Designer/designer-jet4.mdb");
            var report = document.Reports[0];
            report.CodeBehind("Private Sub Label0_Click()\r\nEnd Sub\r\n");
            report.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Label0");
            var vba = document.GetVbaProject().GetModule("Report_BoundReport").Source;
            var before = Save(document);
            Assert.Throws<InvalidOperationException>(() => document.Forms[0].SetPageSettings(Labels()));
            Assert.Throws<OperationCanceledException>(() => report.SetPageSettings(Labels(), new System.Threading.CancellationToken(true)));
            Assert.Throws<NotSupportedException>(() => report.SetPageSettings(new AccessReportPageSettings(16840, 11908, 0, 0, 0, 0)));
            Assert.Throws<ArgumentException>(() => report.SetPageSettings(Labels(4099)));
            Assert.Throws<ArgumentException>(() => report.SetPageSettings(Labels(height: 499)));
            Assert.Throws<ArgumentException>(() => report.SetPageSettings(Labels(5355)));
            Assert.Throws<ArgumentException>(() => report.SetPageSettings(new AccessReportPageSettings(11908, 16840, 3000, 0, 3000, 0)));
            Assert.Equal(before, Save(document));

            report.SetPageSettings(Labels());
            var printed = Save(document);
            Assert.Throws<ArgumentException>(() => report.Controls["Label0"].Bounds = Bounds(1001, 100, 4000, 400));
            Assert.Throws<ArgumentException>(() => report.Controls["Label0"].Bounds = Bounds(100, 1401, 4000, 400));
            Assert.Equal(printed, Save(document));
            report.Controls["Label0"].Bounds = Bounds(1000, 1400, 4000, 400);
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            Assert.Equal(2, copy.Reports[0].ReadPageSettings().Columns!.Count);
            var label = copy.Reports[0].Definition!.Children.Single(n => n.Name == "Detail").Children.Single();
            Assert.Equal(1000, label.LeftTwips);
            Assert.Equal("[Event Procedure]", Assert.Single(label.EventBindings).Expression);
            Assert.Equal(vba, copy.GetVbaProject().GetModule("Report_BoundReport").Source);
        }

        [Fact]
        public void LaterLayoutEditsRespectExplicitAndDefaultColumnDimensions() {
            using var document = Load("Designer/designer-jet4.mdb");
            var report = document.Reports[0];
            report.CodeBehind("Private Sub Report_Close()\r\nEnd Sub\r\n");
            report.SetEventBinding(AccessEventKind.Close, "[Event Procedure]");
            var project = document.GetVbaProject();
            project.DeleteModule("DesignerModule");
            document.SetVbaProject(project);
            report.SetPageSettings(Labels());
            Assert.Throws<ArgumentException>(() => report.EditLayout(l => l.Label("Outside", "No", 5010, 700, 1000, 300)));
            report.EditLayout(l => l.Label("Inside", "Yes", 100, 700, 1000, 300));
            report.Width = Twips(5000);
            report.SetPageSettings(new AccessReportPageSettings(11908, 16840, 400, 480, 500, 520,
                new AccessReportColumns(2, AccessReportColumnOrder.AcrossThenDown, columnSpacing: Twips(300))));
            var before = Save(document);
            Assert.Throws<ArgumentException>(() => report.Width = Twips(5355));
            Assert.Throws<ArgumentException>(() => report.Sections[AccessSection.Detail].Height = Twips(15000));
            Assert.Equal(before, Save(document));
            report.Width = Twips(5354);
            using var copy = AccessDocument.Load(new MemoryStream(Save(document)));
            var saved = copy.Reports[0];
            Assert.Equal(5354, saved.Definition!.WidthTwips);
            var columns = Assert.IsType<AccessReportColumns>(saved.ReadPageSettings().Columns);
            Assert.Equal((2, AccessReportColumnOrder.AcrossThenDown, 300), (columns.Count, columns.Order, columns.ColumnSpacingTwips));
            Assert.Null(columns.ItemWidth);
            Assert.Null(columns.ItemHeight);
            var detail = saved.Definition.Children.Single(n => n.Name == "Detail");
            Assert.Equal(new[] { "Label0", "Inside" }, detail.Children.Select(c => c.Name));
        }

        [Fact]
        public void ConflictingPrinterModeInOverlayBlocksBasePrintEdits() {
            using var original = Load("Application/objects-jet4.mdb");
            var bytes = Save(original);
            var mode = original.Reports[0].Definition!.Properties.Single(p => p.NativeCode == 679).Payload.GetBytes();
            // DEVMODEW has dmOrientation at byte 76. The ANSI mode in Blob remains portrait.
            var header = mode.AsSpan(68, 24);
            int start = bytes.AsSpan().IndexOf(header);
            Assert.True(start >= 0);
            Assert.Equal(start, bytes.AsSpan().LastIndexOf(header));
            Assert.Equal(1, BitConverter.ToInt16(bytes, start + 8));
            bytes[start + 8] = 2;
            using var document = AccessDocument.Load(new MemoryStream(bytes));
            var report = document.Reports[0];
            Assert.Throws<InvalidDataException>(() => report.ReadPageSettings());
            Assert.Throws<InvalidDataException>(() => report.SetPageSettings(Labels()));
            Assert.Throws<InvalidDataException>(() => report.Width = Twips(8000));
            Assert.Throws<InvalidDataException>(() => report.Sections[AccessSection.PageFooter].Height = Twips(900));
            Assert.False(document.IsModified);
            Assert.Equal(bytes, Save(document));
        }
    }
}
