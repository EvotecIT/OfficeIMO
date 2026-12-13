namespace OfficeIMO.Access.Tests {
    [Collection("Shared Access application fixtures")]
    public sealed class AccessScriptCatalogTests {
        private static AccessDocument LoadFixture() => AccessDocument.Load(Path.Combine(
            AppContext.BaseDirectory, "Fixtures", "Designer", "designer-ace12.accdb"));

        private static AccessDocument Open(AccessNativeWriter writer) {
            using var stream = new MemoryStream();
            writer.Write(stream, default);
            stream.Position = 0;
            return AccessDocument.Load(stream);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void AppendDoesNotRequireDecodingAnExistingAction(bool empty) {
            using var source = LoadFixture();
            using var document = empty ? EmptyDirectory(source) : OpaqueScripts(source);
            Assert.Equal(AccessFormatProfile.Ace14, document.Profile);
            Assert.Equal(empty ? 0 : 2, document.Macros.Count);
            Assert.All(document.Macros, script => Assert.False(script.HasDefinition));
            Assert.True(document.Capabilities.Single(c => c.Operation == "application.macro.create").IsSupported);
            Assert.False(document.Capabilities.Single(c => c.Operation == "application.macro.edit").IsSupported);
            Assert.Throws<ArgumentException>(() => document.Macros.Add("AutoKeys", AccessMacroAction.Beep));
            var original = document.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            var count = document.Macros.Count;
            using (document.BeginUpdate()) {
                document.Macros.Add("ReviewOrder", AccessMacroAction.StopMacro);
                Assert.True(document.Capabilities.Single(c => c.Operation == "application.macro.edit").IsSupported);
            }
            Assert.False(document.IsModified);
            Assert.Equal(count, document.Macros.Count);
            Assert.False(document.Capabilities.Single(c => c.Operation == "application.macro.edit").IsSupported);
            document.Macros.Add("ReviewOrder", AccessMacroAction.Beep).SetActions(AccessMacroAction.StopMacro);
            using var output = new MemoryStream();
            document.Save(output);
            output.Position = 0;
            using var copy = AccessDocument.Load(output);
            Assert.Equal(count + 1, copy.Macros.Count);
            Assert.Single(copy.Macros["ReviewOrder"].Definition!.Actions, AccessMacroAction.StopMacro);
            if (!empty) {
                Assert.Throws<NotSupportedException>(() => copy.Macros["StopHere"].SetActions(AccessMacroAction.Beep));
                Assert.False(copy.Macros["AutoExec"].HasDefinition);
            }
            var saved = copy.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            Assert.Equal(original.Count + 1, saved.Count);
            foreach (var entry in original) {
                var bytes = saved[entry.Key];
                if (entry.Key == "Scripts/\u0003DirData") Assert.Equal(entry.Value, bytes.Take(entry.Value.Length));
                else Assert.Equal(entry.Value, bytes);
            }
        }

        // Build synthetic inputs in memory. Public ACE 14 removal and startup editing remain excluded.
        private static AccessDocument EmptyDirectory(AccessDocument source) {
            using var single = Open(source.NativeDatabase!.RemoveApplicationObject(source.Macros["AutoExec"],
                16 * 1024 * 1024, default, null, null));
            return Open(single.NativeDatabase!.RemoveApplicationObject(single.Macros["StopHere"],
                16 * 1024 * 1024, default, null, null));
        }

        private static AccessDocument OpaqueScripts(AccessDocument source) {
            var changes = source.Macros.Select(m => m.Streams.Single()).ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            foreach (var bytes in changes.Values) bytes[40] = 255;
            return Open(source.NativeDatabase!.BuildApplicationStreamReplacement(changes, 16 * 1024 * 1024, default));
        }
    }
}
