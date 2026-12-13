using OfficeIMO.Access;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessResourceTests {
        private static string Fixture => Path.Combine(AppContext.BaseDirectory, "Fixtures", "Resources", "shared-image.accdb");

        private static byte[] Png() {
            var image = new OfficeRasterImage(64, 64);
            var noise = new Random(17);
            for (int y = 0; y < image.Height; y++)
                for (int x = 0; x < image.Width; x++)
                    image.SetPixel(x, y, OfficeColor.FromRgb((byte)noise.Next(256), (byte)noise.Next(256), (byte)noise.Next(256)));
            return OfficePngWriter.Encode(image);
        }

        private static AccessAttachment File(AccessResourceInfo resource) => Assert.Single(resource.Data!.EnumerateAttachments());

        [Fact]
        public void NewApplicationStoresImagesWithoutExposingStorageAsUserTables() {
            using var plain = AccessDocument.Create();
            Assert.Throws<NotSupportedException>(() => plain.Resources.AddPng("Logo", Png()));
            using var app = AccessDocument.Create(new AccessCreateOptions { IncludeSharedResources = true });
            app.Tables.Add("Items").Columns.Add("ItemId", AccessDataType.Int32);
            Assert.Empty(app.Resources);
            byte[] png = Png();
            var logo = app.Resources.AddPng("SalesLogo", png);
            Assert.Equal(1, logo.NativeId);
            Assert.Equal(1, logo.Data!.ForeignKey);
            using var buffer = new MemoryStream();
            app.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            Assert.Equal("Items", Assert.Single(copy.Tables).Name);
            Assert.Equal(png, File(Assert.Single(copy.Resources)).GetBytes());
            var next = copy.Resources.AddPng("Other", png);
            Assert.Equal(2, next.NativeId);
            Assert.Equal(2, next.Data!.ForeignKey);

            using var mdb = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Mdb });
            Assert.Throws<NotSupportedException>(() => AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Mdb, IncludeSharedResources = true }));
            Assert.False(mdb.Capabilities.Single(c => c.Operation == "application.resource.png.create").IsSupported);
            Assert.Throws<NotSupportedException>(() => mdb.Resources.AddPng("Logo", png));
        }

        [Fact]
        public async Task ARejectedFirstApplicationObjectLeavesTheNewModelEditable() {
            using var app = AccessDocument.Create();
            var items = app.Tables.Add("Items");
            items.Columns.Add("ItemId", AccessDataType.Int32);
            items.Indexes.AddPrimaryKey("PrimaryKey", "ItemId");
            void Append(int id) => items.AppendRow(new AccessRowValues { ["ItemId"] = id });

            Assert.Throws<NotSupportedException>(() => app.Resources.AddPng("Logo", Png()));
            Append(1);
            Assert.ThrowsAny<ArgumentException>(() => app.Forms.Add("bad[name", new AccessDesign("Items")));
            Append(2);
            Assert.ThrowsAny<ArgumentException>(() => app.Macros.Add("not a name", AccessMacroAction.Beep));
            Append(3);
            using (app.BeginUpdate())
                Assert.Throws<InvalidOperationException>(() => app.Macros.Add("StopHere", AccessMacroAction.Beep));
            Append(4);

            app.Macros.Add("StopHere", AccessMacroAction.Beep);
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".accdb");
            try {
                app.Save(path);
                using var saved = AccessDocument.Load(path);
                saved.Tables["Items"].EditRows(new[] { AccessRowEdit.Delete(1) });
                Task pending = saved.SaveAsync();
                saved.Tables["Items"].EditRows(new[] { AccessRowEdit.Delete(2) });
                await pending;
                saved.Save();
                using var result = AccessDocument.Load(path);
                Assert.Equal(new object?[] { 3, 4 }, result.Tables["Items"].ReadRows().Select(row => row["ItemId"]));
                Assert.Equal("StopHere", Assert.Single(result.Macros).Name);
            } finally { System.IO.File.Delete(path); }
        }

        [Fact]
        public void AddPngAllocatesDistinctParentsAndKeepsExistingHandlesAcrossRollbackAndReopen() {
            using var source = AccessDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Designer", "designer-ace12.accdb"));
            using var sample = AccessDocument.Load(Fixture);
            var original = File(sample.Resources.Single(r => r.Name == "SalesLogo")).GetBytes();
            var theme = Assert.Single(source.Resources);
            var themeBytes = File(theme).GetEncodedBytes();
            var replacement = Png();
            AccessResourceInfo removed;
            using (source.BeginUpdate()) {
                removed = source.Resources.AddPng("SalesLogo", original);
                removed.ReplacePng(replacement);
                Assert.Equal(replacement, File(removed).GetBytes());
            }
            Assert.Same(theme, Assert.Single(source.Resources));
            Assert.Null(removed.Data);
            Assert.False(source.IsModified);
            Assert.Throws<ArgumentException>(() => source.Resources.AddPng("../Logo", original));
            Assert.Throws<ArgumentException>(() => source.Resources.AddPng("Logo", new byte[4]));
            Assert.Throws<OperationCanceledException>(() => source.Resources.AddPng("Logo", original, new CancellationToken(true)));
            Assert.False(source.IsModified);
            var first = source.Resources.AddPng("SalesLogo", original);
            Assert.Throws<ArgumentException>(() => source.Resources.AddPng("saleslogo", replacement));
            var second = source.Resources.AddPng("Banner_2", replacement);
            Assert.NotEqual(first.Data!.ForeignKey, second.Data!.ForeignKey);
            Assert.Equal(original, File(first).GetBytes());
            Assert.Equal(themeBytes, File(theme).GetEncodedBytes());
            using var buffer = new MemoryStream();
            source.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            Assert.Equal(3, copy.Resources.Count);
            var banner = copy.Resources.Single(r => r.NativeId == second.NativeId);
            Assert.Equal("Banner_2.png", File(banner).FileName);
            Assert.Equal(replacement, File(banner).GetBytes());
            copy.Resources.Single(r => r.NativeId == first.NativeId).ReplacePng(replacement);
            Assert.Equal(themeBytes, File(copy.Resources.Single(r => r.NativeId == theme.NativeId)).GetEncodedBytes());
            Assert.Equal(3, copy.Audit().Objects.Count(o => o.Kind == "resource"));
        }

        [Fact]
        public void ReplaceSharedPngPreservesThemeAndOtherApplicationStreamsAcrossChainedEdits() {
            using var source = AccessDocument.Load(Fixture);
            var logo = source.Resources.Single(r => r.Name == "SalesLogo");
            var theme = source.Resources.Single(r => r.Name == "Office Theme");
            var originalTheme = File(theme).GetEncodedBytes();
            var original = File(logo).GetBytes();
            var replacement = Png();
            Assert.True(source.Capabilities.Single(c => c.Operation == "application.resource.png.replace").IsSupported);
            logo.ReplacePng(original);
            Assert.False(source.IsModified);
            using (source.BeginUpdate()) {
                logo.ReplacePng(replacement);
                Assert.Equal(replacement, File(logo).GetBytes());
                Assert.Equal(originalTheme, File(theme).GetEncodedBytes());
            }
            Assert.False(source.IsModified);
            Assert.Equal(original, File(logo).GetBytes());
            logo.ReplacePng(replacement);
            using (source.BeginUpdate()) {
                logo.ReplacePng(original);
                Assert.Equal(original, File(logo).GetBytes());
            }
            Assert.Equal(replacement, File(logo).GetBytes());
            Assert.Equal(2, source.Audit().Objects.Count(o => o.Kind == "resource"));
            using var buffer = new MemoryStream();
            source.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            var saved = copy.Resources.Single(r => r.NativeId == logo.NativeId);
            Assert.Equal(logo.NativeRecord.GetBytes(), saved.NativeRecord.GetBytes());
            Assert.Equal("Logo.png", File(saved).FileName);
            Assert.Equal(replacement, File(saved).GetBytes());
            Assert.Equal(originalTheme, File(copy.Resources.Single(r => r.NativeId == theme.NativeId)).GetEncodedBytes());
            var streams = copy.ApplicationStreams.ToDictionary(s => s.Path);
            Assert.Equal(source.ApplicationStreams.Count, streams.Count);
            foreach (var stream in source.ApplicationStreams)
                Assert.Equal(stream.Payload.GetBytes(), streams[stream.Path].Payload.GetBytes());
        }

        [Fact]
        public void PngAndStandaloneMacroShareTheCommittedProjection() {
            using var source = AccessDocument.Load(Fixture);
            var logo = source.Resources.Single(r => r.Name == "SalesLogo");
            var replacement = Png();
            using (var edit = source.BeginUpdate()) {
                source.Macros["StopHere"].SetActions(AccessMacroAction.Beep, AccessMacroAction.StopMacro);
                logo.ReplacePng(replacement);
                source.Forms["BoundForm1"].SetClickMacro("Title1", AccessMacroAction.StopMacro);
                edit.Commit();
            }
            using var buffer = new MemoryStream();
            source.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            Assert.Equal(2, copy.Macros["StopHere"].Definition!.Actions.Count);
            Assert.Equal(replacement, File(copy.Resources.Single(r => r.Name == "SalesLogo")).GetBytes());
            var label = copy.Forms["BoundForm1"].Definition!.Children.SelectMany(section => section.Children)
                .Single(c => c.Name == "Title1");
            Assert.Single(Assert.Single(label.EventBindings).EmbeddedMacro!.Actions);
        }

        [Fact]
        public void InvalidOrCancelledImageChangesLeaveTheResourceUntouched() {
            using var document = AccessDocument.Load(Fixture);
            var logo = document.Resources.Single(r => r.Name == "SalesLogo");
            var original = File(logo).GetEncodedBytes();
            var replacement = Png();
            Assert.Throws<NotSupportedException>(() => document.Resources.Single(r => r.Type == "thmx").ReplacePng(replacement));
            Assert.Throws<OperationCanceledException>(() => logo.ReplacePng(replacement, new CancellationToken(true)));
            Assert.Throws<ArgumentException>(() => logo.ReplacePng(replacement.Take(32).ToArray()));
            Assert.False(document.IsModified);
            Assert.Equal(original, File(logo).GetEncodedBytes());
            using var limited = AccessDocument.Load(Fixture, new AccessLoadOptions { MaxValueBytes = 4096 });
            Assert.Throws<InvalidDataException>(() => limited.Resources.Single(r => r.Name == "SalesLogo").ReplacePng(replacement));
            Assert.False(limited.IsModified);
        }
    }
}
