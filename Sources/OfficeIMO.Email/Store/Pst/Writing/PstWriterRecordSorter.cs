namespace OfficeIMO.Email.Store;

/// <summary>
/// Sorts fixed-size journal records with a bounded number of them in memory. More records than that are sorted in runs
/// on disk, which are then merged.
/// </summary>
internal sealed class PstWriterRecordSorter<T> where T : struct {
    private const int MergeFanIn = 32;
    private readonly string _pathPrefix;
    private readonly Comparison<T> _compare;
    private readonly Action<BinaryWriter, T> _write;
    private readonly Func<BinaryReader, T> _read;

    internal PstWriterRecordSorter(string journalPath, Comparison<T> compare,
        Action<BinaryWriter, T> write, Func<BinaryReader, T> read) {
        _pathPrefix = string.Concat(journalPath, ".sort.");
        _compare = compare;
        _write = write;
        _read = read;
    }

    internal IEnumerable<T> Sort(IEnumerable<T> records, int count, int maximumRecordsInMemory) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumRecordsInMemory);
        return count <= maximumRecordsInMemory
            ? SortInMemory(records, count)
            : SortRuns(records, maximumRecordsInMemory);
    }

    private List<T> SortInMemory(IEnumerable<T> records, int count) {
        var values = new List<T>(count);
        values.AddRange(records);
        values.Sort(_compare);
        return values;
    }

    private IEnumerable<T> SortRuns(IEnumerable<T> records, int maximumRecordsInMemory) {
        var ownedRuns = new HashSet<string>(StringComparer.Ordinal);
        try {
            List<string> runs = CreateRuns(records, maximumRecordsInMemory, ownedRuns);
            while (runs.Count > 1) {
                var merged = new List<string>((runs.Count + MergeFanIn - 1) / MergeFanIn);
                for (int offset = 0; offset < runs.Count; offset += MergeFanIn) {
                    string[] group = runs.Skip(offset).Take(MergeFanIn).ToArray();
                    string output = NewRunPath(ownedRuns);
                    MergeRuns(group, output);
                    merged.Add(output);
                    foreach (string path in group) {
                        PstWriterWorkingFile.TryDelete(path);
                        ownedRuns.Remove(path);
                    }
                }
                runs = merged;
            }
            using (var run = new RunReader(runs[0], _read)) {
                for (; run.HasValue; run.MoveNext()) yield return run.Current;
            }
        } finally {
            foreach (string path in ownedRuns) PstWriterWorkingFile.TryDelete(path);
        }
    }

    private List<string> CreateRuns(IEnumerable<T> records, int maximumRecordsInMemory, HashSet<string> ownedRuns) {
        var runs = new List<string>();
        var values = new List<T>(maximumRecordsInMemory);
        void WriteRun() {
            values.Sort(_compare);
            string path = NewRunPath(ownedRuns);
            using (BinaryWriter writer = CreateRun(path)) {
                foreach (T value in values) _write(writer, value);
            }
            runs.Add(path);
            values.Clear();
        }
        foreach (T record in records) {
            values.Add(record);
            if (values.Count == maximumRecordsInMemory) WriteRun();
        }
        if (values.Count > 0) WriteRun();
        return runs;
    }

    private void MergeRuns(IReadOnlyList<string> inputs, string outputPath) {
        var readers = new List<RunReader>(inputs.Count);
        try {
            foreach (string path in inputs) readers.Add(new RunReader(path, _read));
            using (BinaryWriter writer = CreateRun(outputPath)) {
                while (true) {
                    RunReader? selected = null;
                    foreach (RunReader reader in readers) {
                        if (!reader.HasValue) continue;
                        if (selected == null || _compare(reader.Current, selected.Current) < 0) selected = reader;
                    }
                    if (selected == null) break;
                    _write(writer, selected.Current);
                    selected.MoveNext();
                }
            }
        } finally {
            foreach (RunReader reader in readers) reader.Dispose();
        }
    }

    private string NewRunPath(HashSet<string> ownedRuns) {
        string path = string.Concat(_pathPrefix, Guid.NewGuid().ToString("N"));
        ownedRuns.Add(path);
        return path;
    }

    private static BinaryWriter CreateRun(string path) => new BinaryWriter(new FileStream(path, FileMode.CreateNew,
        FileAccess.Write, FileShare.Read, 64 * 1024, FileOptions.SequentialScan), Encoding.UTF8, leaveOpen: false);

    private sealed class RunReader : IDisposable {
        private readonly FileStream _stream;
        private readonly BinaryReader _reader;
        private readonly Func<BinaryReader, T> _read;
        private readonly long _length;

        internal RunReader(string path, Func<BinaryReader, T> read) {
            _stream = new FileStream(path, FileMode.Open, FileAccess.Read,
                FileShare.Read, 16 * 1024, FileOptions.SequentialScan);
            _reader = new BinaryReader(_stream, Encoding.UTF8, leaveOpen: true);
            _read = read;
            _length = _stream.Length;
            MoveNext();
        }

        internal bool HasValue { get; private set; }
        internal T Current { get; private set; }

        internal void MoveNext() {
            HasValue = _stream.Position < _length;
            if (HasValue) Current = _read(_reader);
        }

        public void Dispose() {
            _reader.Dispose();
            _stream.Dispose();
        }
    }
}
