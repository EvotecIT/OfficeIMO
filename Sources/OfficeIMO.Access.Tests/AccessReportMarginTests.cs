namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessReportMarginTests {
        private static AccessDocument Load(string file) =>
            AccessDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", file));

        [Theory]
        [InlineData("Application/objects-ace12.accdb")]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Designer/designer-jet4.mdb")]
        public void SavedMarginsPreserveCallerPaperAndRequirePrintableSpace(string file) {
            using var document = Load(file);
            var report = Assert.Single(document.Reports);
            var saved = report.ReadPageSettings();
            Assert.Equal((11908, 16840), (saved.WidthTwips, saved.HeightTwips));
            Assert.Equal((360, 360, 360, 360), (saved.LeftMarginTwips, saved.TopMarginTwips, saved.RightMarginTwips, saved.BottomMarginTwips));
            Assert.Throws<InvalidOperationException>(() => document.Forms[0].ReadPageSettings());
            var page = report.ReadPageSettings(16840, 11908);
            Assert.Equal((16840, 11908), (page.WidthTwips, page.HeightTwips));
            Assert.Equal((360, 360, 360, 360), (page.LeftMarginTwips, page.TopMarginTwips, page.RightMarginTwips, page.BottomMarginTwips));
            Assert.Throws<ArgumentOutOfRangeException>("width", () => report.ReadPageSettings(720, 1000));
            Assert.Throws<ArgumentOutOfRangeException>("height", () => report.ReadPageSettings(1000, 720));
            Assert.Throws<InvalidOperationException>(() => document.Forms[0].ReadPageSettings(1000, 1000));
        }

        [Theory]
        [InlineData(1, 1, 12240, 15840)]
        [InlineData(1, 2, 15840, 12240)]
        [InlineData(5, 1, 12240, 20160)]
        [InlineData(9, 2, 16840, 11908)]
        [InlineData(2, 1, 12240, 15840)]
        [InlineData(3, 1, 15840, 24480)]
        [InlineData(4, 1, 24480, 15840)]
        [InlineData(4, 2, 15840, 24480)]
        [InlineData(6, 1, 7920, 12240)]
        [InlineData(7, 2, 15120, 10440)]
        [InlineData(8, 1, 16838, 23811)]
        [InlineData(10, 1, 11906, 16838)]
        [InlineData(11, 2, 11906, 8391)]
        [InlineData(14, 1, 12240, 18720)]
        [InlineData(15, 1, 12189, 15591)]
        [InlineData(16, 1, 14400, 20160)]
        [InlineData(17, 2, 24480, 15840)]
        [InlineData(18, 1, 12240, 15840)]
        [InlineData(19, 1, 5580, 12780)]
        [InlineData(20, 1, 5940, 13680)]
        [InlineData(21, 1, 6480, 14940)]
        [InlineData(22, 1, 6840, 15840)]
        [InlineData(23, 1, 7200, 16560)]
        [InlineData(24, 1, 24480, 31680)]
        [InlineData(25, 1, 31680, 48960)]
        [InlineData(26, 1, 48960, 63360)]
        [InlineData(37, 1, 5580, 10800)]
        [InlineData(38, 1, 5220, 9360)]
        [InlineData(39, 1, 21420, 15840)]
        [InlineData(40, 1, 12240, 17280)]
        [InlineData(41, 2, 18720, 12240)]
        [InlineData(44, 1, 12960, 15840)]
        [InlineData(45, 1, 14400, 15840)]
        [InlineData(46, 1, 21600, 15840)]
        [InlineData(50, 1, 13680, 17280)]
        [InlineData(51, 2, 21600, 13680)]
        [InlineData(52, 1, 17280, 25920)]
        [InlineData(53, 2, 18274, 13349)]
        [InlineData(54, 1, 12240, 15840)]
        [InlineData(56, 1, 13680, 17280)]
        [InlineData(59, 2, 18274, 12240)]
        [InlineData(75, 2, 12240, 15840)]
        [InlineData(90, 1, 17280, 15840)]
        [InlineData(66, 1, 23811, 33676)]
        [InlineData(70, 2, 8391, 5953)]
        public void StandardPaperUsesTheDeclaredOrientationAndIgnoresInactiveDimensions(int code, int orientation, int width, int height) {
            using var document = Load("Application/objects-ace12.accdb");
            var report = document.Reports[0];
            SetModes(report, Mode(false, 3, orientation, code, 2, 2), Mode(true, 3, orientation, code, 1, 1));
            var settings = report.ReadPageSettings();
            Assert.Equal((width, height), (settings.WidthTwips, settings.HeightTwips));
        }

        [Theory]
        [InlineData(12, 257, 364)]
        [InlineData(13, 182, 257)]
        [InlineData(27, 110, 220)]
        [InlineData(28, 162, 229)]
        [InlineData(29, 324, 458)]
        [InlineData(30, 229, 324)]
        [InlineData(31, 114, 162)]
        [InlineData(32, 114, 229)]
        [InlineData(33, 250, 353)]
        [InlineData(34, 176, 250)]
        [InlineData(35, 176, 125)]
        [InlineData(36, 110, 230)]
        [InlineData(42, 250, 353)]
        [InlineData(43, 100, 148)]
        [InlineData(47, 220, 220)]
        [InlineData(55, 210, 297)]
        [InlineData(57, 227, 356)]
        [InlineData(58, 305, 487)]
        [InlineData(60, 210, 330)]
        [InlineData(61, 148, 210)]
        [InlineData(62, 182, 257)]
        [InlineData(63, 322, 445)]
        [InlineData(64, 174, 235)]
        [InlineData(65, 201, 276)]
        [InlineData(67, 297, 420)]
        [InlineData(68, 322, 445)]
        [InlineData(69, 200, 148)]
        [InlineData(76, 420, 297)]
        [InlineData(77, 297, 210)]
        [InlineData(78, 210, 148)]
        [InlineData(79, 364, 257)]
        [InlineData(80, 257, 182)]
        [InlineData(81, 148, 100)]
        [InlineData(82, 148, 200)]
        [InlineData(83, 148, 105)]
        [InlineData(88, 128, 182)]
        [InlineData(89, 182, 128)]
        [InlineData(71, 240, 332)]
        [InlineData(72, 216, 277)]
        [InlineData(73, 120, 235)]
        [InlineData(74, 90, 205)]
        [InlineData(84, 332, 240)]
        [InlineData(85, 277, 216)]
        [InlineData(86, 235, 120)]
        [InlineData(87, 205, 90)]
        [InlineData(91, 105, 235)]
        [InlineData(92, 235, 105)]
        [InlineData(93, 188, 260)]
        [InlineData(94, 130, 184)]
        [InlineData(95, 140, 203)]
        [InlineData(96, 102, 165)]
        [InlineData(97, 102, 176)]
        [InlineData(98, 125, 176)]
        [InlineData(99, 110, 208)]
        [InlineData(100, 110, 220)]
        [InlineData(101, 120, 230)]
        [InlineData(102, 160, 230)]
        [InlineData(103, 120, 309)]
        [InlineData(104, 229, 324)]
        [InlineData(105, 324, 458)]
        [InlineData(106, 260, 188)]
        [InlineData(107, 184, 130)]
        [InlineData(108, 203, 140)]
        [InlineData(109, 165, 102)]
        [InlineData(110, 176, 102)]
        [InlineData(111, 176, 125)]
        [InlineData(112, 208, 110)]
        [InlineData(113, 220, 110)]
        [InlineData(114, 230, 120)]
        [InlineData(115, 230, 160)]
        [InlineData(116, 309, 120)]
        [InlineData(117, 324, 229)]
        [InlineData(118, 458, 324)]
        public void MetricPaperAgreesWithExplicitPrinterDimensionsInBothOrientations(int code, int width, int height) {
            using var document = Load("Application/objects-ace12.accdb");
            var report = document.Reports[0];
            int x = (int)Math.Round(width * 1440m / 25.4m);
            int y = (int)Math.Round(height * 1440m / 25.4m);
            foreach (int orientation in new[] { 1, 2 }) {
                SetModes(report, Mode(false, 3, orientation, code), Mode(true, 13, orientation, 0, width * 10, height * 10));
                var page = report.ReadPageSettings();
                Assert.Equal(orientation == 1 ? (x, y) : (y, x), (page.WidthTwips, page.HeightTwips));
            }
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        public void LandscapeEnvelopeUsesTheSavedMarginsAndRequiresSpaceForAllSections(string fixture) {
            var bytes = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", fixture));
            using var original = AccessDocument.Load(new MemoryStream(bytes));
            var modes = original.Reports[0].Definition!.Properties.Where(p => p.NativeCode is 190 or 679).ToArray();
            Assert.Equal(2, modes.Length);
            // Change only the orientation and paper code in both public headers.
            // Retain the native storage, including the compact Jet designer overlay.
            var offsets = modes.Select(mode => {
                var prefix = mode.Payload.GetBytes().AsSpan(0, 100);
                int start = bytes.AsSpan().IndexOf(prefix);
                Assert.True(start >= 0);
                Assert.Equal(start, bytes.AsSpan().LastIndexOf(prefix));
                return start + (mode.NativeCode == 190 ? 44 : 76);
            }).ToArray();
            AccessDocument Landscape(byte code) {
                var copy = (byte[])bytes.Clone();
                foreach (int offset in offsets) {
                    copy[offset] = 2;
                    copy[offset + 2] = code;
                }
                return AccessDocument.Load(new MemoryStream(copy));
            }

            using var narrow = Landscape(20); // US #10
            var small = narrow.Reports[0];
            var settings = small.ReadPageSettings();
            Assert.Equal((13680, 5940), (settings.WidthTwips, settings.HeightTwips));
            Assert.Throws<ArgumentException>(() => small.CreateUnboundReportPage(settings));

            using var document = Landscape(28); // C5
            var report = document.Reports[0];
            var page = report.CreateUnboundReportPage(report.ReadPageSettings());
            var drawing = page.CreateDrawing();
            Assert.Equal(649.15d, drawing.Width);
            Assert.Equal(459.2d, drawing.Height);
            Assert.Equal(7690, page.Sections.Last().TopTwips);
            Assert.Equal("Synthetic report output", page.Sections[1].Content.Values["Label0"]);
            Assert.False(document.IsModified);
        }

        [Fact]
        public void CustomPaperConvertsMetricEdgesOnceAndKeepsMarginsOnTheirNamedEdges() {
            using var document = Load("Application/objects-ace12.accdb");
            var report = document.Reports[0];
            SetModes(report, Mode(false, 13, 2, 0, 1000, 1500), Mode(true, 13, 2, 0, 1000, 1500));
            var root = report.Definition!;
            var margins = root.Properties.Single(p => p.NativeCode == 189).Payload.GetBytes();
            using (var writer = new BinaryWriter(new MemoryStream(margins))) {
                foreach (int value in new[] { 200, 400, 600, 800 }) writer.Write(value);
            }
            report.Definition = new AccessDesignerNode(root.NativeKind, root.Properties.Select(p => p.NativeCode == 189
                ? new AccessDesignerProperty(234, 189, 11, 0, margins, null, 0, 0) : p).ToArray(), root.Children.ToArray());
            var page = report.ReadPageSettings();
            Assert.Equal((8504, 5669), (page.WidthTwips, page.HeightTwips));
            Assert.Equal((200, 400, 600, 800), (page.LeftMarginTwips, page.TopMarginTwips, page.RightMarginTwips, page.BottomMarginTwips));
            SetModes(report, Mode(false, 13, 1, 0, 100, 100));
            Assert.Throws<InvalidDataException>(() => report.ReadPageSettings());
        }

        [Fact]
        public void ConflictingOrIncompletePrinterModesNeverSelectAnImplicitSheet() {
            using var document = Load("Application/objects-ace12.accdb");
            var report = document.Reports[0];
            SetModes(report, Mode(false, 3, 1, 9), Mode(true, 3, 2, 9));
            Assert.Throws<InvalidDataException>(() => report.ReadPageSettings());
            var explicitSheet = report.ReadPageSettings(1000, 1200);
            Assert.Equal((1000, 1200, 360), (explicitSheet.WidthTwips, explicitSheet.HeightTwips, explicitSheet.TopMarginTwips));
            SetModes(report);
            Assert.Throws<NotSupportedException>(() => report.ReadPageSettings());
            SetModes(report, Mode(false, 3, 1, 9), Mode(false, 3, 1, 9));
            Assert.Throws<NotSupportedException>(() => report.ReadPageSettings());
            foreach (var mode in new[] { Mode(false, 2, 1, 9), Mode(false, 3, 0, 9), Mode(false, 3, 1, 48), Mode(true, 3, 1, 49),
                Mode(false, 3, 1, 119), Mode(false, 3, 1, 256),
                Mode(false, 1, 1, 9), Mode(false, 5, 1, 0, 1000, 1500) }) {
                SetModes(report, mode);
                Assert.Throws<NotSupportedException>(() => report.ReadPageSettings());
            }
            SetModes(report, Mode(false, 13, 1, 0, -1, 1000));
            Assert.Throws<InvalidDataException>(() => report.ReadPageSettings());
            SetModes(report, Mode(false, 3, 1, 9), Mode(true, 3, 1, 9, extra: 1));
            Assert.Throws<InvalidDataException>(() => report.ReadPageSettings());
            SetModes(report, new AccessDesignerProperty(235, 190, 11, 0, new byte[48], null, 0, 0));
            Assert.Throws<InvalidDataException>(() => report.ReadPageSettings());
        }

        private static void SetModes(AccessDesigner report, params AccessDesignerProperty[] modes) {
            var root = report.Definition!;
            var properties = root.Properties.Where(p => p.NativeCode is not (190 or 679)).Concat(modes).ToArray();
            report.Definition = new AccessDesignerNode(root.NativeKind, properties, root.Children.ToArray());
        }

        private static AccessDesignerProperty Mode(bool unicode, int fields, int orientation, int paper,
            int width = 0, int length = 0, int extra = 0) {
            byte[] data = new byte[unicode ? 220 : 156];
            using var writer = new BinaryWriter(new MemoryStream(data));
            writer.BaseStream.Position = unicode ? 68 : 36;
            writer.Write((ushort)data.Length);
            writer.Write((ushort)extra);
            writer.Write(fields);
            writer.Write((short)orientation);
            writer.Write((short)paper);
            writer.Write((short)length);
            writer.Write((short)width);
            return new AccessDesignerProperty(unicode ? 419u : 235u, (ushort)(unicode ? 679 : 190), 11, 0, data, null, 0, 0);
        }

        [Theory]
        [InlineData(1953, AccessReportColumnOrder.AcrossThenDown, 1)]
        [InlineData(1954, AccessReportColumnOrder.DownThenAcross, 0)]
        public void SavedColumnGridKeepsSpacingOrderAndOptionalItemSize(int layout, AccessReportColumnOrder order, int defaults) {
            using var document = Load("Application/objects-ace12.accdb");
            var report = document.Reports[0];
            var root = report.Definition!;
            void Grid(int count, int direction, int spacing) {
                var data = root.Properties.Single(p => p.NativeCode == 189).Payload.GetBytes();
                using var writer = new BinaryWriter(new MemoryStream(data));
                writer.BaseStream.Position = 20;
                foreach (int value in new[] { 2000, 600, defaults, count, spacing, 80, direction })
                    writer.Write(value);
                var properties = root.Properties.Select(p => p.NativeCode == 189
                    ? new AccessDesignerProperty(234, 189, 11, 0, data, null, 0, 0) : p).ToArray();
                report.Definition = new AccessDesignerNode(root.NativeKind, properties, root.Children.ToArray());
            }
            Grid(3, layout, 240);
            var columns = Assert.IsType<AccessReportColumns>(report.ReadPageSettings().Columns);
            Assert.Equal((3, order, 240, 80), (columns.Count, columns.Order, columns.ColumnSpacingTwips, columns.RowSpacingTwips));
            Assert.Equal(defaults == 0 ? 2000 : (int?)null, columns.ItemWidthTwips);
            Assert.Equal(defaults == 0 ? 600 : (int?)null, columns.ItemHeightTwips);
            Grid(3, 0, 240);
            Assert.Throws<NotSupportedException>(() => report.ReadPageSettings());
            Assert.Null(report.ReadPageSettings(12000, 16000).Columns);
            Grid(3, layout, -1);
            Assert.Throws<InvalidDataException>(() => report.ReadPageSettings());
            Grid(0, layout, 240);
            Assert.Throws<InvalidDataException>(() => report.ReadPageSettings());
        }

        [Fact]
        public void DistinctMarginsKeepTheirEdgesAndInvalidRecordsFailClosed() {
            using var document = Load("Application/objects-ace12.accdb");
            var report = document.Reports[0];
            var root = report.Definition!;
            var data = new byte[56];
            void SetMargins(int left, int top, int right, int bottom) {
                using var writer = new BinaryWriter(new MemoryStream(data));
                writer.Write(left);
                writer.Write(top);
                writer.Write(right);
                writer.Write(bottom);
                var properties = root.Properties.Select(p => p.NativeCode == 189
                    ? new AccessDesignerProperty(p.NativeId, p.NativeCode, p.NativeType, p.NativeDefaultWidth, data, null, 0, 0)
                    : p).ToArray();
                report.Definition = new AccessDesignerNode(root.NativeKind, properties, root.Children.ToArray());
            }

            SetMargins(120, 240, 360, 480);
            var page = report.ReadPageSettings(481, 721);
            Assert.Equal((120, 240, 360, 480), (page.LeftMarginTwips, page.TopMarginTwips, page.RightMarginTwips, page.BottomMarginTwips));
            SetMargins(120, -1, 360, 480);
            Assert.Throws<InvalidDataException>(() => report.ReadPageSettings(481, 721));
            SetMargins(int.MaxValue, 0, 1, 0);
            Assert.Throws<ArgumentOutOfRangeException>("width", () => report.ReadPageSettings(int.MaxValue, 721));
        }

        [Theory]
        [InlineData("Designer/designer-jet4.mdb", "Bound report", "Contacts")]
        [InlineData("Application/objects-jet4.mdb", "Synthetic OfficeIMO report", null)]
        public void CompactReportsRetainAccessSectionsAndInertBindings(string file, string caption, string? source) {
            using var document = Load(file);
            var report = Assert.Single(document.Reports);
            var root = Assert.IsType<AccessDesignerNode>(report.Definition);
            var diagnostic = source == null ? "access.application.compact-captions" : "access.application.compact-properties";
            Assert.Contains(report.Diagnostics, d => d.Code == diagnostic && d.Location == report.Id.ToString());
            Assert.Equal(6994, root.WidthTwips);
            Assert.Equal(caption, root.Caption);
            Assert.Equal(source, root.RecordSource);
            if (source != null)
                Assert.Contains(document.Dependencies, d => d.SourceObjectId == report.Id && d.Kind == "record-source"
                    && d.TargetObjectId == document.Tables[source].Id);
            Assert.Equal(1134, root.Children.Single(n => n.Name == "PageHeaderSection").HeightTwips);
            Assert.Equal(1134, root.Children.Single(n => n.Name == "PageFooterSection").HeightTwips);
            var detail = root.Children.Single(n => n.Name == "Detail");
            Assert.Equal(5952, detail.HeightTwips);
            var label = Assert.Single(detail.Children);
            Assert.Equal("Synthetic report output", label.Caption);
            Assert.Equal(100, label.LeftTwips);
            Assert.Equal(100, label.TopTwips);
            Assert.Equal(4000, label.WidthTwips);
            Assert.Equal(400, label.HeightTwips);
            if (source == null) {
                Assert.Throws<KeyNotFoundException>(() => report.Controls["Detail"].Caption = "Changed");
                report.Width = Twips(6994);
                report.Controls["Label0"].Bounds = Bounds(100, 100, 4000, 400);
            }
            if (source == null) Assert.Throws<NotSupportedException>(() => report.PrepareReport());
            else Assert.Equal(source, report.PrepareReport().RecordSource);
            Assert.False(document.IsModified);
        }

        [Theory]
        [InlineData("Application/objects-jet4.mdb")]
        [InlineData("Application/objects-ace12.accdb")]
        public void DesktopReportLabelBoundsStaySynchronizedThroughRollbackSaveAndRestore(string file) {
            using var document = Load(file);
            var report = Assert.Single(document.Reports);
            var original = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            void AssertBounds(AccessDesigner host, int x, int y, int w, int h) {
                var page = host.CreateUnboundReportPage(host.ReadPageSettings());
                var label = Assert.Single(page.Sections[1].Content.Layout.Children);
                Assert.Equal((x, y, w, h), (label.LeftTwips!.Value, label.TopTwips!.Value, label.WidthTwips!.Value, label.HeightTwips!.Value));
            }
            Assert.Throws<ArgumentOutOfRangeException>(() => report.Controls["Label0"].Bounds = Bounds(6500, 100, 500, 300));
            Assert.False(document.IsModified);
            using (document.BeginUpdate()) {
                report.Controls["Label0"].Bounds = Bounds(300, 128, 3500, 500);
                AssertBounds(report, 300, 128, 3500, 500);
            }
            AssertBounds(report, 100, 100, 4000, 400);
            Assert.False(document.IsModified);
            report.Controls["Label0"].Bounds = Bounds(300, 128, 3500, 500);
            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var saved = Assert.Single(copy.Reports);
            AssertBounds(saved, 300, 128, 3500, 500);
            saved.Controls["Label0"].Bounds = Bounds(100, 100, 4000, 400);
            Assert.Equal(original.Count, copy.ApplicationStreams.Count);
            foreach (var stream in copy.ApplicationStreams) Assert.Equal(original[stream.Path], stream.Payload.GetBytes());
        }

        [Fact]
        public void CompactCaptionEditsKeepTheNativeOverlayAndControlIndexIntact() {
            using var document = Load("Application/objects-jet4.mdb");
            var form = document.Forms["FixtureForm"];
            var report = document.Reports["FixtureReport"];
            var original = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            var assessment = document.AssessSave("copy.accdb");
            foreach (var host in new[] { form, report })
                Assert.Contains(assessment.Diagnostics, d => d.Code == "access.conversion.blocked.designer-delta" &&
                    d.Location == host.Id.ToString() && d.LossKind == OfficeConversionLossKind.Unassessed);

            using (document.BeginUpdate()) {
                form.Caption = "Temporary";
                report.Controls["Label0"].Caption = "Temporary label";
                Assert.Equal("Temporary", form.Definition!.Caption);
            }
            Assert.False(document.IsModified);
            foreach (var stream in document.ApplicationStreams)
                Assert.Equal(original[stream.Path], stream.Payload.GetBytes());

            form.Caption = "Orders";
            report.Caption = "Orders by month";
            report.Controls["Label0"].Caption = "Łódź";
            using var buffer = new MemoryStream();
            document.Save(buffer);
            using var copy = AccessDocument.Load(buffer);
            Assert.Equal("Orders", copy.Forms["FixtureForm"].Definition!.Caption);
            var saved = copy.Reports["FixtureReport"];
            Assert.Equal("Orders by month", saved.Definition!.Caption);
            var label = Assert.Single(saved.Definition.Children.Single(n => n.Name == "Detail").Children);
            Assert.Equal("Łódź", label.Caption);
            Assert.Contains(label.Properties, p => p.NativeId == 282 && p.NativeCode == 587);
            Assert.Equal(original.Count, copy.ApplicationStreams.Count);
            foreach (var stream in copy.ApplicationStreams)
                if (stream.Path != form.StoragePath + "Blob" && stream.Path != report.StoragePath + "Blob")
                    Assert.Equal(original[stream.Path], stream.Payload.GetBytes());
            saved.Width = Twips(8000);
            saved.Width = Twips(6994);
            saved.Caption = "Synthetic OfficeIMO report";
            saved.Controls["Label0"].Caption = "Synthetic report output";
            copy.Forms["FixtureForm"].Caption = "Synthetic OfficeIMO form";
            foreach (var stream in copy.ApplicationStreams)
                Assert.Equal(original[stream.Path], stream.Payload.GetBytes());
        }

        [Fact]
        public void CompactChangesRequireMatchingStructureAndDisjointKnownProperties() {
            using var document = Load("Application/objects-jet4.mdb");
            var form = document.Forms["FixtureForm"];
            Assert.Equal("Synthetic OfficeIMO form", form.Definition!.Caption);
            Assert.Equal(5952, Assert.Single(form.Definition.Children).HeightTwips);
            Assert.Throws<NotSupportedException>(() => form.SetEventBinding(AccessEventKind.Open, "=1"));
            var report = document.Reports["FixtureReport"];
            byte[] Bytes(string name) => report.Streams.Single(s => s.Path == report.StoragePath + name).Payload.GetBytes();
            var original = AccessNativeDesigner.Read(Bytes("Blob"), 1000, default)!;
            var delta = Bytes("BlobDelta");
            var combined = report.Definition!;
            Assert.Contains(combined.Properties, p => p.NativeId == 419 && p.NativeCode == 679);
            Assert.Contains(combined.Children.Single(n => n.Name == "Detail").Children.Single().Properties,
                p => p.NativeId == 282 && p.NativeCode == 587);
            Assert.Null(AccessNativeDesigner.ReadAdditiveDelta(original, delta.Take(delta.Length - 1).ToArray(), 1000, default));
            var changed = (byte[])delta.Clone();
            changed[8] = 150; // A form cannot supply properties to a report.
            Assert.Null(AccessNativeDesigner.ReadAdditiveDelta(original, changed, 1000, default));
            changed = (byte[])delta.Clone();
            BitConverter.GetBytes(221u).CopyTo(changed, 10); // Existing caption identity.
            Assert.Null(AccessNativeDesigner.ReadAdditiveDelta(original, changed, 1000, default));
            changed = (byte[])delta.Clone();
            changed[14] ^= 1; // Unknown property code for a recognized identity.
            Assert.Null(AccessNativeDesigner.ReadAdditiveDelta(original, changed, 1000, default));
            Assert.False(document.IsModified);
        }

        [Theory]
        [InlineData("Designer/designer-ace12.accdb")] // The stored profile is ACE 14.
        public void UnsupportedReportsNeverFallBackToPrinterDefaults(string file) {
            using var document = Load(file);
            Assert.Throws<NotSupportedException>(() => document.Reports[0].ReadPageSettings());
            Assert.Throws<NotSupportedException>(() => document.Reports[0].ReadPageSettings(11908, 16840));
        }
    }
}
