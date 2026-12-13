using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessDesktopReportTests {
        [Fact]
        public void OmittedTopLetsTheLastControlFitButNeverClip() {
            using var document = OpenReport();
            var report = document.Reports["Listing"];
            var plan = report.PrepareReport();
            var rows = new[] { Row(11), Row(22) };
            AccessReportPage[] Pages(int height, AccessReportColumns? columns = null) =>
                plan.Paginate("Items", rows, CultureInfo.InvariantCulture, new DateTime(2026, 1, 1),
                    new AccessReportPageSettings(5000, height + 200, 100, 100, 100, 100, columns)).ToArray();
            // The second 600-twip Detail has 400 twips available. Only the blank tail may split.
            var page = Assert.Single(Pages(1000));
            Assert.Equal(2, page.Sections.Count);
            var svg = OfficeDrawingSvgExporter.ToSvg(page.CreateDrawing());
            Assert.Contains(">11</text>", svg);
            Assert.Contains(">22</text>", svg);
            Assert.Equal(2, Pages(999).Length);
            Assert.Throws<ArgumentException>(() => Pages(1000,
                new AccessReportColumns(2, AccessReportColumnOrder.AcrossThenDown, itemWidth: 2400, itemHeight: 399)));
            Assert.Throws<NotSupportedException>(() => report.EditLayout(l => l.RemoveControl("Quantity")));
            Assert.False(document.IsModified);
        }

        [Theory]
        [InlineData(1, -1)]
        [InlineData(0, 0)]
        public void UnknownDefaultsAndFieldMetadataPreventRendering(byte template, int fieldMetadata) {
            using var document = OpenReport(template, fieldMetadata);
            Assert.Throws<NotSupportedException>(() => document.Reports["Listing"].PrepareReport(AccessPreviewMode.StoredLayout));
            Assert.False(document.IsModified);
        }

        private static AccessRowValues Row(int value) => new AccessRowValues { ["Units"] = value };

        // Minimal expanded Access layout. Use synthetic printer and name-map bytes so the
        // fixture contains no machine-specific printer configuration or source paths.
        private static AccessDocument OpenReport(byte template = 0, int fieldMetadata = -1) {
            using var model = AccessDocument.Create();
            model.Tables.Add("Items").Columns.Add("Units", AccessDataType.Int32);
            using var app = model.BuildApplication();
            var report = app.Reports.Add("Listing", new AccessDesign("Example", 2400, 600)
                .TextBox("Quantity", app.Tables["Items"].Columns["Units"], 100, 0, 1000, 400));
            var root = report.Definition!;
            var detail = root.Children.Single();
            using var blob = new MemoryStream();
            using var writer = new BinaryWriter(blob, Encoding.Unicode, true);
            void Record(uint id, ushort code, uint type, uint width, byte[] payload) {
                writer.Write(id);
                writer.Write(code);
                writer.Write(type);
                writer.Write(width);
                writer.Write(payload.Length);
                writer.Write(payload);
            }
            void Copy(AccessDesignerProperty p) => Record(p.NativeId, p.NativeCode, p.NativeType, p.NativeDefaultWidth, p.Payload.GetBytes());
            void Root(int code) => Copy(root.Properties.Single(p => p.NativeCode == code));

            writer.Write((short)21);
            writer.Write((short)20);
            writer.Write(0);
            writer.Write((short)151);
            Root(150);
            Record(105, 141, 3, 4, BitConverter.GetBytes((short)400));
            Record(106, 129, 3, 4, BitConverter.GetBytes((short)10190));
            Record(107, 12, 3, 4, BitConverter.GetBytes((short)6030));
            Record(206, 364, 8, 8, new byte[8]);
            Root(376);
            Record(209, 377, 11, 4, new byte[252]);
            Root(156);
            Root(17);
            Record(234, 189, 11, 0, new byte[56]);
            Record(235, 190, 11, 0, new byte[5364]);
            Record(236, 191, 11, 0, new byte[66]);
            Record(305, 452, 1, 1, new byte[1]);
            Record(395, 564, 1, 1, new byte[1]);
            Record(419, 679, 11, 0, new byte[5428]);
            Record(420, 680, 11, 0, new byte[124]);
            writer.Write(255);
            writer.Write((short)2);
            writer.Write((short)109);
            Record(61, 11, 2, 1, new[] { template });
            writer.Write(253);
            writer.Write((short)152);
            foreach (var p in detail.Properties) Copy(p);
            writer.Write(254);
            writer.Write((short)109);
            foreach (var p in detail.Children.Single().Properties.Where(p => p.NativeCode != 141)) Copy(p);
            Record(299, 0, 3, 4, BitConverter.GetBytes(fieldMetadata));
            writer.Write(253);

            var changes = new Dictionary<string, byte[]> {
                [report.StoragePath + "Blob"] = blob.ToArray(),
                [report.StoragePath + "PropData"] = new byte[] { 0, 0, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0, 2, 1, 0, 0, 0, 0, 0, 0, 0 }
            };
            using var saved = new MemoryStream();
            app.Save(saved);
            saved.Position = 0;
            using var source = AccessDocument.Load(saved);
            using var output = new MemoryStream();
            source.NativeDatabase!.BuildApplicationStreamReplacement(changes, 16 * 1024 * 1024, default).Write(output, default);
            output.Position = 0;
            return AccessDocument.Load(new MemoryStream(output.ToArray()));
        }
    }
}
