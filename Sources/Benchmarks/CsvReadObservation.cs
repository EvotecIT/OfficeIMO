namespace OfficeIMO.Csv.Benchmarks;

public readonly record struct CsvReadObservation(
    int Rows,
    int Cells,
    long Characters,
    ulong Checksum);

internal struct CsvObservationAccumulator {
    private const ulong ChecksumOffset = 14695981039346656037UL;
    private const ulong ChecksumPrime = 1099511628211UL;
    private int _cells;
    private long _characters;
    private ulong _checksum;

    internal void Add(string? value) => Add(value.AsSpan());

    internal void Add(ReadOnlySpan<char> value) {
        if (_cells == 0) {
            _checksum = ChecksumOffset;
        }

        _cells++;
        _characters += value.Length;
        // The running value stays in a local. Written back per character, its cost depends on whether the JIT keeps the
        // field in a register at each call site, which can outweigh the reader under measurement.
        ulong checksum = _checksum;
        foreach (char character in value) checksum = (checksum ^ character) * ChecksumPrime;
        _checksum = (checksum ^ (ulong)value.Length) * ChecksumPrime;
    }

    internal CsvReadObservation ToObservation(int rows) =>
        new(rows, _cells, _characters, _cells == 0 ? ChecksumOffset : _checksum);
}
