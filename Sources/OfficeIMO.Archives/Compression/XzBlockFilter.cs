namespace OfficeIMO.Archives.Compression;

/// <summary>One size-preserving filter named by an XZ Block Header.</summary>
internal readonly struct XzBlockFilter {
    private readonly BranchFilterKind? _branch;
    private readonly uint _property;

    internal XzBlockFilter(int deltaDistance) {
        _branch = null;
        _property = (uint)deltaDistance;
    }

    internal XzBlockFilter(BranchFilterKind branch, uint start) {
        _branch = branch;
        _property = start;
    }

    /// <summary>Creates block-local state and connects the filter to its downstream decoder or output sink.</summary>
    internal Action<byte[], int, int> Connect(Action<byte[], int, int> emit, out Action? finish) {
        if (_branch is { } kind) {
            var branch = new BranchFilterDecoder(kind, _property, emit);
            finish = branch.Finish;
            return branch.Write;
        }

        var delta = new DeltaFilter((int)_property);
        var scratch = new byte[8 * 1024];
        finish = null;
        return (buffer, offset, count) => {
            // A downstream inverse can read this scratch but must leave the upstream history intact.
            while (count > 0) {
                int take = Math.Min(count, scratch.Length);
                delta.Decode(buffer, offset, scratch, 0, take);
                emit(scratch, 0, take);
                offset += take;
                count -= take;
            }
        };
    }
}
