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
            Assert.Equal((11908, 16840), (saved.Width, saved.Height));
            Assert.Equal((360, 360, 360, 360), (saved.LeftMargin, saved.TopMargin, saved.RightMargin, saved.BottomMargin));
            Assert.Throws<InvalidOperationException>(() => document.Forms[0].ReadPageSettings());
            var page = report.ReadPageSettings(16840, 11908);
            Assert.Equal((16840, 11908), (page.Width, page.Height));
            Assert.Equal((360, 360, 360, 360), (page.LeftMargin, page.TopMargin, page.RightMargin, page.BottomMargin));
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
        [InlineData(66, 1, 23811, 33676)]
        [InlineData(70, 2, 8391, 5953)]
        public void StandardPaperUsesTheDeclaredOrientationAndIgnoresInactiveDimensions(int code, int orientation, int width, int height) {
            using var document = Load("Application/objects-ace12.accdb");
            var report = document.Reports[0];
            SetModes(report, Mode(false, 3, orientation, code, 2, 2), Mode(true, 3, orientation, code, 1, 1));
            var settings = report.ReadPageSettings();
            Assert.Equal((width, height), (settings.Width, settings.Height));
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
            Assert.Equal((8504, 5669), (page.Width, page.Height));
            Assert.Equal((200, 400, 600, 800), (page.LeftMargin, page.TopMargin, page.RightMargin, page.BottomMargin));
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
            Assert.Equal((1000, 1200, 360), (explicitSheet.Width, explicitSheet.Height, explicitSheet.TopMargin));
            SetModes(report);
            Assert.Throws<NotSupportedException>(() => report.ReadPageSettings());
            SetModes(report, Mode(false, 3, 1, 9), Mode(false, 3, 1, 9));
            Assert.Throws<NotSupportedException>(() => report.ReadPageSettings());
            foreach (var mode in new[] { Mode(false, 2, 1, 9), Mode(false, 3, 0, 9), Mode(false, 3, 1, 256),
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
            Assert.Equal((3, order, 240, 80), (columns.Count, columns.Order, columns.ColumnSpacing, columns.RowSpacing));
            Assert.Equal(defaults == 0 ? 2000 : (int?)null, columns.ItemWidth);
            Assert.Equal(defaults == 0 ? 600 : (int?)null, columns.ItemHeight);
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
            Assert.Equal((120, 240, 360, 480), (page.LeftMargin, page.TopMargin, page.RightMargin, page.BottomMargin));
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
            Assert.Contains(report.Diagnostics, d => d.Code == diagnostic && d.ObjectId == report.Id);
            Assert.Equal(6994, root.Width);
            Assert.Equal(caption, root.Caption);
            Assert.Equal(source, root.RecordSource);
            if (source != null)
                Assert.Contains(document.Dependencies, d => d.SourceObjectId == report.Id && d.Kind == "record-source"
                    && d.TargetObjectId == document.Tables[source].Id);
            Assert.Equal(1134, root.Children.Single(n => n.Name == "PageHeaderSection").Height);
            Assert.Equal(1134, root.Children.Single(n => n.Name == "PageFooterSection").Height);
            var detail = root.Children.Single(n => n.Name == "Detail");
            Assert.Equal(5952, detail.Height);
            var label = Assert.Single(detail.Children);
            Assert.Equal("Synthetic report output", label.Caption);
            Assert.Equal(100, label.Left);
            Assert.Equal(100, label.Top);
            Assert.Equal(4000, label.Width);
            Assert.Equal(400, label.Height);
            if (source == null) {
                Assert.Throws<NotSupportedException>(() => report.SetCaption("Changed", "Detail"));
                Assert.Throws<NotSupportedException>(() => report.SetWidth(8000));
                report.SetControlBounds("Label0", 100, 100, 4000, 400);
            }
            Assert.Throws<NotSupportedException>(() => report.PrepareReport());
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
                Assert.Equal((x, y, w, h), (label.Left!.Value, label.Top!.Value, label.Width!.Value, label.Height!.Value));
            }
            Assert.Throws<ArgumentOutOfRangeException>(() => report.SetControlBounds("Label0", 6500, 100, 500, 300));
            Assert.False(document.IsModified);
            using (document.BeginUpdate()) {
                report.SetControlBounds("Label0", 300, 128, 3500, 500);
                AssertBounds(report, 300, 128, 3500, 500);
            }
            AssertBounds(report, 100, 100, 4000, 400);
            Assert.False(document.IsModified);
            report.SetControlBounds("Label0", 300, 128, 3500, 500);
            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            var saved = Assert.Single(copy.Reports);
            AssertBounds(saved, 300, 128, 3500, 500);
            saved.SetControlBounds("Label0", 100, 100, 4000, 400);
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
                    d.ObjectId == host.Id && d.LossKind == OfficeConversionLossKind.Unassessed);

            using (document.BeginUpdate()) {
                form.SetCaption("Temporary");
                report.SetCaption("Temporary label", "Label0");
                Assert.Equal("Temporary", form.Definition!.Caption);
            }
            Assert.False(document.IsModified);
            foreach (var stream in document.ApplicationStreams)
                Assert.Equal(original[stream.Path], stream.Payload.GetBytes());

            form.SetCaption("Orders");
            report.SetCaption("Orders by month");
            report.SetCaption("Łódź", "Label0");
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
            Assert.Throws<NotSupportedException>(() => saved.SetWidth(8000));
            saved.SetCaption("Synthetic OfficeIMO report");
            saved.SetCaption("Synthetic report output", "Label0");
            copy.Forms["FixtureForm"].SetCaption("Synthetic OfficeIMO form");
            foreach (var stream in copy.ApplicationStreams)
                Assert.Equal(original[stream.Path], stream.Payload.GetBytes());
        }

        [Fact]
        public void CompactChangesRequireMatchingStructureAndDisjointKnownProperties() {
            using var document = Load("Application/objects-jet4.mdb");
            var form = document.Forms["FixtureForm"];
            Assert.Equal("Synthetic OfficeIMO form", form.Definition!.Caption);
            Assert.Equal(5952, Assert.Single(form.Definition.Children).Height);
            Assert.Throws<NotSupportedException>(() => form.SetEventBinding(AccessEventKind.Open, "=1"));
            Assert.Throws<NotSupportedException>(() => form.SetSectionHeight(AccessSection.Detail, 6100));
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
