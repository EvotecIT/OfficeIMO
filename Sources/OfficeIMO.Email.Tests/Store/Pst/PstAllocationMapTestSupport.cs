using System.Reflection;

namespace OfficeIMO.Email.Store.Tests;

internal static class PstAllocationMapTestSupport {
    private const BindingFlags PrivateInstance = BindingFlags.Instance | BindingFlags.NonPublic;

    internal static T Field<T>(object owner, string name) =>
        (T)owner.GetType().GetField(name, PrivateInstance)!.GetValue(owner)!;

    internal static PstWriterFile WriterFile(EmailStorePstWriter writer) =>
        Field<PstWriterFile>(Field<PstStoreWriterCore>(writer, "_core"), "_file");

    internal static void RegisterThrough(PstWriterFile file, long end) =>
        typeof(PstWriterFile).GetMethod("RegisterMapPagesThrough", PrivateInstance)!.Invoke(file, new object[] { end });

    internal static CountingMapPages CountMapWrites(PstWriterFile file) {
        PstWriterAllocationMap map = Field<PstWriterAllocationMap>(file, "_allocationMap");
        PstWriterWorkingFile original = Field<PstWriterWorkingFile>(map, "_pages");
        // Count the real map writes without adding an instrumentation API to the library.
        var counted = new CountingMapPages(Path.Combine(Path.GetTempPath(), "officeimo-amap-" + Guid.NewGuid().ToString("N")));
        original.Position = 0;
        original.CopyTo(counted);
        original.Dispose();
        counted.WriteCalls = 0;
        typeof(PstWriterAllocationMap).GetField("_pages", PrivateInstance)!.SetValue(map, counted);
        return counted;
    }

    internal sealed class CountingMapPages : PstWriterWorkingFile {
        internal long WriteCalls { get; set; }

        internal CountingMapPages(string path) : base(path) { }

        public override void Write(byte[] buffer, int offset, int count) {
            WriteCalls++;
            base.Write(buffer, offset, count);
        }
    }
}
