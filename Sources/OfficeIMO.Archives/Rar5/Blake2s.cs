namespace OfficeIMO.Archives.Rar5;

/// <summary>Unkeyed BLAKE2s and BLAKE2sp as defined in RFC 7693 and the BLAKE2 paper.</summary>
internal static class Blake2s {
    private const int BlockSize = 64;
    private const int DigestSize = 32;
    private const int Lanes = 8;
    private static readonly uint[] InitialWords = {
        0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19
    };
    private static readonly byte[] Schedule = {
        0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15,
        14, 10, 4, 8, 9, 15, 13, 6, 1, 12, 0, 2, 11, 7, 5, 3,
        11, 8, 12, 0, 5, 2, 15, 13, 10, 14, 3, 6, 7, 1, 9, 4,
        7, 9, 3, 1, 13, 12, 11, 14, 2, 6, 5, 10, 4, 0, 15, 8,
        9, 0, 5, 7, 2, 4, 10, 15, 14, 1, 11, 12, 6, 8, 3, 13,
        2, 12, 6, 10, 0, 11, 8, 3, 4, 13, 7, 5, 15, 14, 1, 9,
        12, 5, 1, 15, 14, 13, 4, 10, 0, 7, 6, 3, 9, 2, 8, 11,
        13, 11, 7, 14, 12, 1, 3, 9, 5, 0, 15, 4, 8, 6, 2, 10,
        6, 15, 14, 9, 11, 3, 0, 8, 12, 2, 13, 7, 1, 4, 10, 5,
        10, 2, 8, 4, 7, 6, 1, 5, 15, 11, 9, 14, 3, 12, 13, 0
    };

    private const uint TreeParameter = 0x02080020; // Digest length 32, fanout 8, depth 2.

    internal static byte[] Digest(byte[] input, CancellationToken token = default) {
        var digest = new byte[DigestSize];
        var node = new Node(0x01010020, 0, 0, false);
        for (int offset = 0; offset < input.Length;) {
            token.ThrowIfCancellationRequested();
            int count = Math.Min(65536, input.Length - offset);
            node.Append(input, offset, count);
            offset += count;
        }
        token.ThrowIfCancellationRequested();
        node.Finish(digest, 0);
        return digest;
    }

    internal static byte[] TreeDigest(byte[] input, int offset, int length, CancellationToken token) {
        var tree = new TreeHasher();
        while (length > 0) {
            token.ThrowIfCancellationRequested();
            int count = Math.Min(65536, length);
            tree.Append(input, offset, count);
            length -= count;
            offset += count;
        }
        token.ThrowIfCancellationRequested();
        return tree.Finish();
    }

    /// <summary>Assignments to the eight leaves follow 64-byte stripes independent of input chunk boundaries.</summary>
    internal sealed class TreeHasher {
        private readonly Node[] _leaves = new Node[Lanes];
        private int _lane;
        private int _stripeBytes;

        internal TreeHasher() {
            for (int lane = 0; lane < Lanes; lane++)
                _leaves[lane] = new Node(TreeParameter, (uint)lane, 0x20000000, lane == Lanes - 1);
        }

        internal void Append(byte[] data, int offset, int length) {
            while (length > 0) {
                int count = Math.Min(BlockSize - _stripeBytes, length);
                _leaves[_lane].Append(data, offset, count);
                offset += count;
                length -= count;
                _stripeBytes += count;
                if (_stripeBytes == BlockSize) {
                    _lane = (_lane + 1) % Lanes;
                    _stripeBytes = 0;
                }
            }
        }

        internal byte[] Finish() {
            var leafDigests = new byte[Lanes * DigestSize];
            for (int lane = 0; lane < Lanes; lane++) _leaves[lane].Finish(leafDigests, lane * DigestSize);
            var root = new Node(TreeParameter, 0, 0x20010000, true);
            root.Append(leafDigests, 0, leafDigests.Length);
            var digest = new byte[DigestSize];
            root.Finish(digest, 0);
            return digest;
        }
    }

    private sealed class Node {
        private readonly uint[] _state = (uint[])InitialWords.Clone();
        private readonly byte[] _pending = new byte[BlockSize];
        private readonly uint[] _words = new uint[16];
        private readonly uint[] _work = new uint[16];
        private readonly bool _lastNode;
        private ulong _consumed;
        private int _pendingBytes;

        internal Node(uint mode, uint offset, uint depth, bool lastNode) {
            _state[0] ^= mode;
            _state[2] ^= offset;
            _state[3] ^= depth;
            _lastNode = lastNode;
        }

        internal void Append(byte[] data, int offset, int length) {
            while (length > 0) {
                // Keep even a full block until another byte establishes that it is not the final block.
                if (_pendingBytes == BlockSize) {
                    _consumed += BlockSize;
                    Compress(_state, _pending, 0, _consumed, false, false, _words, _work);
                    _pendingBytes = 0;
                }
                int count = Math.Min(BlockSize - _pendingBytes, length);
                Buffer.BlockCopy(data, offset, _pending, _pendingBytes, count);
                _pendingBytes += count;
                offset += count;
                length -= count;
            }
        }

        internal void Finish(byte[] digest, int digestOffset) {
            Array.Clear(_pending, _pendingBytes, BlockSize - _pendingBytes);
            Compress(_state, _pending, 0, _consumed + (uint)_pendingBytes, true, _lastNode, _words, _work);
            for (int i = 0; i < _state.Length; i++) {
                for (int j = 0; j < sizeof(uint); j++) digest[digestOffset + i * sizeof(uint) + j] = (byte)(_state[i] >> (8 * j));
            }
        }
    }

    private static void Compress(uint[] state, byte[] block, int offset, ulong count, bool lastBlock, bool lastNode,
        uint[] words, uint[] work) {
        for (int i = 0; i < words.Length; i++) words[i] = ArchiveLittleEndian.Read32(block, offset + i * sizeof(uint));
        Array.Copy(state, work, state.Length);
        Array.Copy(InitialWords, 0, work, 8, InitialWords.Length);
        work[12] ^= (uint)count;
        work[13] ^= (uint)(count >> 32);
        if (lastBlock) work[14] = ~work[14];
        if (lastNode) work[15] = ~work[15];

        for (int round = 0; round < 10; round++) {
            int order = round * 16;
            for (int i = 0; i < 4; i++) {
                Mix(work, i, i + 4, i + 8, i + 12, words[Schedule[order + 2 * i]], words[Schedule[order + 2 * i + 1]]);
            }
            for (int i = 0; i < 4; i++) {
                Mix(work, i, 4 + ((i + 1) & 3), 8 + ((i + 2) & 3), 12 + ((i + 3) & 3),
                    words[Schedule[order + 8 + 2 * i]], words[Schedule[order + 9 + 2 * i]]);
            }
        }

        for (int i = 0; i < state.Length; i++) state[i] ^= work[i] ^ work[i + 8];
    }

    private static void Mix(uint[] v, int a, int b, int c, int d, uint first, uint second) {
        v[a] = unchecked(v[a] + v[b] + first);
        v[d] = RotateRight(v[d] ^ v[a], 16);
        v[c] = unchecked(v[c] + v[d]);
        v[b] = RotateRight(v[b] ^ v[c], 12);
        v[a] = unchecked(v[a] + v[b] + second);
        v[d] = RotateRight(v[d] ^ v[a], 8);
        v[c] = unchecked(v[c] + v[d]);
        v[b] = RotateRight(v[b] ^ v[c], 7);
    }

    private static uint RotateRight(uint word, int count) => (word >> count) | (word << (32 - count));
}
