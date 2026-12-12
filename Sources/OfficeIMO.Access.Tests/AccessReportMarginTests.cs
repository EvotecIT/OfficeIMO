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
            var page = report.ReadPageSettings(16840, 11908);
            Assert.Equal((16840, 11908), (page.Width, page.Height));
            Assert.Equal((360, 360, 360, 360), (page.LeftMargin, page.TopMargin, page.RightMargin, page.BottomMargin));
            Assert.Throws<ArgumentOutOfRangeException>("width", () => report.ReadPageSettings(720, 1000));
            Assert.Throws<ArgumentOutOfRangeException>("height", () => report.ReadPageSettings(1000, 720));
            Assert.Throws<InvalidOperationException>(() => document.Forms[0].ReadPageSettings(1000, 1000));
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
            var diagnostic = source == null ? "access.application.compact-inspection" : "access.application.compact-properties";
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
                Assert.Throws<NotSupportedException>(() => report.SetCaption("Changed"));
                Assert.Throws<NotSupportedException>(() => report.SetWidth(8000));
                Assert.Throws<NotSupportedException>(() => report.SetControlBounds("Label0", 100, 100, 2000, 400));
            }
            Assert.Throws<NotSupportedException>(() => report.PrepareReport());
            Assert.False(document.IsModified);
        }

        [Fact]
        public void CompactChangesRequireMatchingStructureAndDisjointKnownProperties() {
            using var document = Load("Application/objects-jet4.mdb");
            var form = document.Forms["FixtureForm"];
            Assert.Equal("Synthetic OfficeIMO form", form.Definition!.Caption);
            Assert.Equal(5952, Assert.Single(form.Definition.Children).Height);
            Assert.Throws<NotSupportedException>(() => form.SetEventBinding(AccessEventKind.Open, "=1"));
            Assert.Throws<NotSupportedException>(() => form.SetCaption("Changed"));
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
            Assert.Throws<NotSupportedException>(() => document.Reports[0].ReadPageSettings(11908, 16840));
        }
    }
}
