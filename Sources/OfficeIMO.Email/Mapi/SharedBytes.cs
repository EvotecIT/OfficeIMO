namespace OfficeIMO.Email;

/// <summary>
/// Bytes that several members of the model return, each as an array of its own that the caller may change. The arrays are made
/// when they are first asked for, because most callers read one of them. The retained source is never handed out while
/// another member may still need it.
/// </summary>
internal sealed class SharedBytes {
    private readonly byte[] _source;
    private int _waiting;

    /// <summary>Takes over <paramref name="source"/>, which nothing else may refer to.</summary>
    internal SharedBytes(byte[] source) {
        _source = source;
    }

    /// <summary>Adds a member. All of them are added before the first array is read.</summary>
    internal Member Share() {
        _waiting++;
        return new Member(this);
    }

    /// <summary>The array of one member.</summary>
    internal sealed class Member {
        private readonly object _gate = new object();
        private SharedBytes? _owner;
        private byte[]? _array;

        internal Member(SharedBytes owner) {
            _owner = owner;
            Length = owner._source.Length;
        }

        internal int Length { get; }

        /// <summary>The array of this member, the same one each time.</summary>
        internal byte[] Array {
            get {
                byte[]? array = Volatile.Read(ref _array);
                if (array != null) return array;
                lock (_gate) {
                    if (_array != null) return _array;
                    SharedBytes owner = _owner!;
                    // The last member takes the source. The others have finished copying it by then, as they count down afterwards.
                    if (Volatile.Read(ref owner._waiting) == 1) {
                        array = owner._source;
                    } else {
                        array = (byte[])owner._source.Clone();
                        Interlocked.Decrement(ref owner._waiting);
                    }
                    _owner = null;
                    Volatile.Write(ref _array, array);
                    return array;
                }
            }
        }

        /// <summary>Adds a member with the same bytes, before the array of any is read.</summary>
        internal Member ShareAgain() => _owner?.Share() ?? new SharedBytes((byte[])Array.Clone()).Share();

        /// <summary>The bytes as they are now, to look at without making an array for them.</summary>
        internal byte[] Peek() => Volatile.Read(ref _array) ?? Volatile.Read(ref _owner)?._source ?? Array;
    }
}
