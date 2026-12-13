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

        [Theory]
        [InlineData(true, false)]
        [InlineData(false, false)]
        [InlineData(true, true)]
        public void FirstMacroCreatesMissingDirectoryAndPreservesUnrelatedStorage(bool keepFolder, bool keepProperties) {
            using var source = LoadFixture();
            using var empty = EmptyDirectory(source);
            var properties = new byte[] { 1, 0, 0, 0 };
            var additions = new Dictionary<string, byte[]>();
            if (keepProperties) additions["Scripts/PropData"] = properties;
            using var app = Open(empty.NativeDatabase!.BuildApplicationStreamReplacement(additions,
                16 * 1024 * 1024, default, new HashSet<string> { "Scripts/\u0003DirData" },
                removeStorage: keepFolder ? null : "Scripts"));
            Assert.Empty(app.Macros);
            Assert.True(app.Capabilities.Single(c => c.Operation == "application.macro.create").IsSupported);
            var before = app.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            using (app.BeginUpdate()) {
                app.Macros.Add("Review", AccessMacroAction.Beep);
                Assert.Single(app.Macros);
            }
            Assert.Empty(app.Macros);
            Assert.DoesNotContain(app.ApplicationStreams, s => s.Path == "Scripts/\u0003DirData");
            app.Macros.Add("Review", AccessMacroAction.StopMacro);
            app.Macros.Add("Another", AccessMacroAction.Beep);
            using var output = new MemoryStream();
            app.Save(output);
            output.Position = 0;
            using var saved = AccessDocument.Load(output);
            Assert.Equal(2, saved.Macros.Count);
            Assert.Single(saved.Macros["Review"].Definition!.Actions, AccessMacroAction.StopMacro);
            Assert.Single(saved.Macros["Another"].Definition!.Actions, AccessMacroAction.Beep);
            var after = saved.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            Assert.Equal(before.Count + 3, after.Count);
            foreach (var entry in before) Assert.Equal(entry.Value, after[entry.Key]);
        }

        [Theory]
        [InlineData("Scripts/Unexpected", false)]
        [InlineData("Scripts/0/Blob", true)]
        [InlineData("Scripts/7/Blob", false)]
        public void MissingDirectoryDoesNotAuthorizeReusingOrphanedStorage(string path, bool leaveEmptyFolder) {
            using var source = LoadFixture();
            using var empty = EmptyDirectory(source);
            using var orphan = Open(empty.NativeDatabase!.BuildApplicationStreamReplacement(
                new Dictionary<string, byte[]> { [path] = new byte[] { 1 } }, 16 * 1024 * 1024,
                default, new HashSet<string> { "Scripts/\u0003DirData" }));
            using var stripped = leaveEmptyFolder ? Open(orphan.NativeDatabase!.BuildApplicationStreamReplacement(
                new Dictionary<string, byte[]>(), 16 * 1024 * 1024, default, new HashSet<string> { path })) : null;
            var app = stripped ?? orphan;
            Assert.False(app.Capabilities.Single(c => c.Operation == "application.macro.create").IsSupported);
            Assert.Throws<NotSupportedException>(() => app.Macros.Add("Review", AccessMacroAction.StopMacro));
            Assert.False(app.IsModified);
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
