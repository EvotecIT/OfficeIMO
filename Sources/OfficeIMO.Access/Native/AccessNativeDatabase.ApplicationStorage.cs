using OfficeIMO.Core.Internal;
using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeDatabase {
        private OfficeCompoundFile? _jetApplicationCompound;
        private readonly List<OfficeCompoundFileEntry> _applicationEntries = new List<OfficeCompoundFileEntry>();
        private Dictionary<string, AccessStorageStream> _applicationStreams = new Dictionary<string, AccessStorageStream>(StringComparer.OrdinalIgnoreCase);
        private Dictionary<string, AccessStorageStream> ReadApplicationStorage(CancellationToken cancellation) {
            Dictionary<string, AccessStorageStream> streams = new Dictionary<string, AccessStorageStream>(StringComparer.OrdinalIgnoreCase);
            if (_tables.TryGetValue("MSysAccessStorage", out AccessNativeTable? storage)) ReadAceStorage(storage, streams, cancellation);
            else if (_tables.TryGetValue("MSysAccessObjects", out AccessNativeTable? objects)) ReadJetStorage(objects, streams, cancellation);
            _document.ApplicationStreams = Array.AsReadOnly(streams.Values.ToArray());
            _applicationStreams = streams;
            return streams;
        }

        private void ReadAceStorage(AccessNativeTable table, Dictionary<string, AccessStorageStream> streams, CancellationToken cancellation) {
            RequireFields(table, "Id", "Name", "ParentId", "Type", "Lv");
            Dictionary<int, StorageRecord> records = new Dictionary<int, StorageRecord>();
            using (AccessNativeRowCursor rows = new AccessNativeRowCursor(table, cancellation, rowLimit: MaxCatalogObjects)) while (rows.Read(cancellation)) {
                int id = Convert.ToInt32(RequiredField(table, rows, "Id", cancellation));
                    StorageRecord record = new StorageRecord(id, RequiredName(table, rows, "Name", cancellation),
                    Convert.ToInt32(RequiredField(table, rows, "ParentId", cancellation)),
                    Convert.ToInt32(RequiredField(table, rows, "Type", cancellation)), Field(table, rows, "Lv", cancellation) as byte[]);
                if (records.ContainsKey(id)) throw new InvalidDataException("Native application storage repeats a row identity.");
                records.Add(id, record);
            }
            Dictionary<string, int> paths = ReadAceStoragePaths(records, cancellation);
            foreach (KeyValuePair<string, int> path in paths.Where(x => x.Key.Length != 0 && x.Key != "MSysAccessStorage_SCRATCH")) {
                cancellation.ThrowIfCancellationRequested();
                StorageRecord record = records[path.Value];
                _applicationEntries.Add(new OfficeCompoundFileEntry(record.Name, path.Key, checked((byte)record.Type), record.Bytes?.Length ?? 0));
                if (record.Type == 2) AddStorage(streams, path.Key, record.Bytes ?? Array.Empty<byte>(), record.Id);
            }
        }

        private void ReadJetStorage(AccessNativeTable table, Dictionary<string, AccessStorageStream> streams, CancellationToken cancellation) {
            RequireFields(table, "ID", "Data"); SortedDictionary<int, byte[]> chunks = new SortedDictionary<int, byte[]>();
            using (AccessNativeRowCursor rows = new AccessNativeRowCursor(table, cancellation, rowLimit: MaxCatalogObjects)) while (rows.Read(cancellation)) {
                int id = Convert.ToInt32(RequiredField(table, rows, "ID", cancellation));
                byte[] chunk = (byte[])RequiredField(table, rows, "Data", cancellation);
                if (id > 0) {
                    if (chunks.ContainsKey(id)) throw new InvalidDataException("Native Jet application carrier repeats a chunk identity.");
                    chunks.Add(id, chunk);
                }
            }
            if (chunks.Count == 0) return;
            int size = checked(chunks.Values.Sum(x => x.Length));
            if (size > MaxMetadataBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Access, "MaxMetadataBytes", null, message: "Native Jet application storage exceeds MaxMetadataBytes.");
            byte[] bytes = new byte[size]; int offset = 0;
            foreach (byte[] chunk in chunks.Values) { chunk.CopyTo(bytes, offset); offset += chunk.Length; }
            OfficeCompoundReadOptions limits = new OfficeCompoundReadOptions(MaxCatalogObjects, MaxCatalogObjects, MaxValueBytes, MaxMetadataBytes);
            if (!OfficeCompoundFileReader.TryRead(bytes, limits, cancellation, out OfficeCompoundFile? compound, out _) || compound == null) {
                AddApplicationDiagnostic("access.application.carrier-opaque", "The Jet application carrier is outside the qualified compound layout; its whole-file snapshot remains preserve-only.");
                return;
            }
            _jetApplicationCompound = compound;
            _applicationEntries.AddRange(compound.Entries);
            foreach (KeyValuePair<string, byte[]> pair in compound.Streams) AddStorage(streams, pair.Key, pair.Value, null);
        }

        private static void AddStorage(Dictionary<string, AccessStorageStream> streams, string path, byte[] bytes, int? nativeId) {
            if (path.Split('/').Any(x => x.Length == 0 || x == "." || x == ".." || x.IndexOf('\0') >= 0)
                || streams.ContainsKey(path)) throw new InvalidDataException("Native application storage contains an ambiguous path.");
            streams.Add(path, new AccessStorageStream(path, bytes, nativeId));
        }
        private void AddApplicationDiagnostic(string code, string message) => _document.Diagnostics = Array.AsReadOnly(
            _document.Diagnostics.Concat(new[] { AccessDiagnostics.Create(code, message) }).ToArray());
        private sealed class StorageRecord {
            internal StorageRecord(int id, string name, int parentId, int type, byte[]? bytes) { Id = id; Name = name; ParentId = parentId; Type = type; Bytes = bytes; }
            internal int Id, ParentId, Type; internal string Name; internal byte[]? Bytes;
        }
    }
}
