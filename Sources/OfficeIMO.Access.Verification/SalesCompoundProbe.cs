using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Runtime.Versioning;
using System.Text.Json;

namespace OfficeIMO.Access.Verification;

// Windows reads the compound file that DAO returned from MSysAccessObjects.
// Use only structured storage. Never instantiate an embedded object or Access.
[SupportedOSPlatform("windows")]
internal static class SalesCompoundProbe {
    private const int ReadExclusive = 0x10;
    private const int Limit = 1024 * 1024;

    internal static void Verify(string path) {
        if (!Console.IsInputRedirected || !Console.IsOutputRedirected)
            throw new InvalidOperationException("Run the Jet storage check through Test-SalesApplication.ps1.");
        char[] input = new char[4 * ((Limit + 2) / 3) + 3];
        int length = Console.In.ReadBlock(input, 0, input.Length);
        if (length == input.Length) throw new InvalidDataException("Oversized Jet Sales storage input.");
        byte[] carrier = Convert.FromBase64CharArray(input, 0, length);
        if (carrier.Length is < 512 or > Limit || carrier.Length % 3992 != 0)
            throw new InvalidDataException("Unexpected Jet Sales storage size.");
        var streams = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        int remaining = Limit, entries = 128;
        CreateILockBytesOnHGlobal(IntPtr.Zero, true, out var buffer);
        try {
            buffer.WriteAt(0, carrier, carrier.Length, out int written);
            if (written != carrier.Length) throw new IOException("Incomplete Jet Sales storage.");
            StgOpenStorageOnILockBytes(buffer, null, ReadExclusive, IntPtr.Zero, 0, out var root);
            try { Visit(root, "", 0); }
            finally { Marshal.ReleaseComObject(root); }
        } finally { Marshal.ReleaseComObject(buffer); }

        using var document = AccessDocument.Load(path, new AccessLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
        if (document.Profile != AccessFormatProfile.Jet4 || streams.Count != 48 || document.ApplicationStreams.Count != streams.Count)
            throw new InvalidDataException($"Unexpected Sales stream inventory ({streams.Count}).");
        foreach (var stream in document.ApplicationStreams) {
            if (!streams.TryGetValue(stream.Path, out var bytes) || !bytes.SequenceEqual(stream.Payload.GetBytes()))
                throw new InvalidDataException($"Windows and OfficeIMO disagree on {stream.Path}.");
        }
        var payloads = streams.Where(pair => pair.Key.EndsWith("/Blob", StringComparison.Ordinal) ||
            pair.Key.StartsWith("VBA/VBAProject/VBA/", StringComparison.Ordinal))
            .ToDictionary(pair => pair.Key, pair => pair.Value);
        Console.WriteLine(JsonSerializer.Serialize(new { StreamCount = streams.Count, Payloads = payloads }));

        void Visit(IStorage storage, string prefix, int depth) {
            if (depth > 4) throw new InvalidDataException("Unexpected storage depth.");
            storage.EnumElements(0, IntPtr.Zero, 0, out var items);
            try {
                while (true) {
                    int status = items.Next(1, out var item, out int fetched);
                    if (status == 1 && fetched == 0) break;
                    if (status != 0 || fetched != 1 || --entries < 0 || string.IsNullOrEmpty(item.pwcsName) || item.pwcsName.Contains('/'))
                        throw new InvalidDataException("Invalid Sales storage directory.");
                    string key = prefix + item.pwcsName;
                    if (item.type == 1) {
                        storage.OpenStorage(item.pwcsName, null, ReadExclusive, IntPtr.Zero, 0, out var child);
                        try { Visit(child, key + "/", depth + 1); }
                        finally { Marshal.ReleaseComObject(child); }
                    } else if (item.type == 2 && item.cbSize >= 0 && item.cbSize <= remaining) {
                        byte[] bytes = new byte[(int)item.cbSize];
                        remaining -= bytes.Length;
                        storage.OpenStream(item.pwcsName, IntPtr.Zero, ReadExclusive, 0, out var stream);
                        try {
                            stream.Read(bytes, bytes.Length, out int read);
                            if (read != bytes.Length) throw new IOException($"Incomplete stream {key}.");
                            streams.Add(key, bytes);
                        } finally { Marshal.ReleaseComObject(stream); }
                    } else throw new InvalidDataException($"Unexpected storage entry {key}.");
                }
            } finally { Marshal.ReleaseComObject(items); }
        }
    }

    [DllImport("ole32.dll", PreserveSig = false)]
    private static extern void CreateILockBytesOnHGlobal(IntPtr memory, bool free, out ILockBytes buffer);

    [DllImport("ole32.dll", PreserveSig = false)]
    private static extern void StgOpenStorageOnILockBytes(ILockBytes buffer, IStorage? priority, int mode,
        IntPtr exclude, int reserved, out IStorage storage);

    // COM declarations stop at the last vtable slot needed by the probe.
    [ComImport, Guid("0000000A-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface ILockBytes {
        void ReadAt();
        void WriteAt(long offset, [In, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 2)] byte[] bytes, int size, out int written);
    }

    [ComImport, Guid("0000000C-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IStreamReader {
        void Read([Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 1)] byte[] bytes, int size, out int read);
    }

    [ComImport, Guid("0000000D-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IEnumStat {
        [PreserveSig] int Next(int count, out STATSTG item, out int fetched);
    }

    [ComImport, Guid("0000000B-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IStorage {
        void CreateStream();
        void OpenStream([MarshalAs(UnmanagedType.LPWStr)] string name, IntPtr reserved, int mode, int flags, out IStreamReader stream);
        void CreateStorage();
        void OpenStorage([MarshalAs(UnmanagedType.LPWStr)] string name, IStorage? priority, int mode,
            IntPtr exclude, int reserved, out IStorage child);
        void CopyTo();
        void MoveElementTo();
        void Commit();
        void Revert();
        void EnumElements(int reserved, IntPtr exclude, int flags, out IEnumStat items);
    }
}
