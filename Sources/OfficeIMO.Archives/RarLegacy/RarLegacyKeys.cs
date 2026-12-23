using System.Security.Cryptography;
using OfficeIMO.Archives.Rar5;

namespace OfficeIMO.Archives.RarLegacy;

/// <summary>Derives and caches the AES keys of one legacy RAR archive. The format has no password check value.</summary>
internal sealed class RarLegacyKeys : IDisposable {
    internal const int SaltBytes = 8;
    private const int Rounds = 1 << 18;
    private const int SampleInterval = Rounds / 16;
    private const int MaximumPasswordUnits = 127;
    private const int MaximumCachedKeys = 64;
    private readonly ArchiveLimits _limits;
    private readonly ArchiveBlockBudget _budget;
    private readonly Dictionary<string, Keys> _cache = new(StringComparer.Ordinal);
    private readonly Queue<string> _order = new();

    internal RarLegacyKeys(ArchiveLimits limits, ArchiveBlockBudget budget) {
        _limits = limits;
        _budget = budget;
    }

    internal bool HasPassword => _limits.Rar5Password != null;

    /// <summary>The hashed bytes a read must still pay for, counting each salt of a selection once.</summary>
    internal long UncachedWork(byte[] salt, HashSet<string> planned) {
        string id = Convert.ToBase64String(salt);
        return _limits.Rar5Password is { } password && !_cache.ContainsKey(id) && planned.Add(id) ? Work(password, salt) : 0;
    }

    /// <summary>Returns the key for a salt. The archive owns it, and may clear it when another salt is derived.</summary>
    internal Keys Get(byte[] salt, CancellationToken token) {
        string password = _limits.Rar5Password ?? throw new InvalidOperationException("The legacy RAR password was not checked.");
        string id = Convert.ToBase64String(salt);
        if (_cache.TryGetValue(id, out Keys? cached)) return cached;
        _budget.Charge(0, Work(password, salt));
        Keys keys = Derive(password, salt, token);
        if (_order.Count == MaximumCachedKeys) {
            string oldest = _order.Dequeue();
            _cache[oldest].Dispose();
            _cache.Remove(oldest);
        }
        _cache.Add(id, keys);
        _order.Enqueue(id);
        return keys;
    }

    private static long Work(string password, byte[] salt) =>
        (long)Rounds * (2 * Math.Min(password.Length, MaximumPasswordUnits) + salt.Length + 3);

    internal static Keys Derive(string password, byte[] salt, CancellationToken token) {
        int units = Math.Min(password.Length, MaximumPasswordUnits);
        var material = new byte[2 * units + salt.Length];
        for (int i = 0; i < units; i++) {
            material[2 * i] = (byte)password[i];
            material[2 * i + 1] = (byte)(password[i] >> 8);
        }
        Buffer.BlockCopy(salt, 0, material, 2 * units, salt.Length);
        var counter = new byte[3];
        var iv = new byte[16];
        var key = new byte[16];
        byte[]? digest = null;
        bool complete = false;
        var hash = new RarLegacySha1();
        try {
            for (int round = 0; round < Rounds; round++) {
                if ((round & 1023) == 0) token.ThrowIfCancellationRequested();
                hash.AppendAndMix(material);
                counter[0] = (byte)round;
                counter[1] = (byte)(round >> 8);
                counter[2] = (byte)(round >> 16);
                hash.Append(counter, 0, counter.Length);
                if (round % SampleInterval == 0) {
                    digest = hash.Digest();
                    iv[round / SampleInterval] = digest[19];
                    Rar5EncryptionRecord.Clear(digest);
                }
            }
            digest = hash.Digest();
            for (int i = 0; i < key.Length; i++) key[i] = digest[i ^ 3];
            complete = true;
            return new Keys(key, iv);
        } finally {
            hash.Dispose();
            Rar5EncryptionRecord.Clear(material);
            if (digest != null) Rar5EncryptionRecord.Clear(digest);
            if (!complete) {
                Rar5EncryptionRecord.Clear(key);
                Rar5EncryptionRecord.Clear(iv);
            }
        }
    }

    public void Dispose() {
        foreach (Keys keys in _cache.Values) keys.Dispose();
        _cache.Clear();
        _order.Clear();
    }

    internal sealed class Keys(byte[] key, byte[] iv) : IDisposable {
        internal byte[] Key { get; } = key;
        internal byte[] Iv { get; } = iv;

        internal ICryptoTransform CreateDecryptor() {
            using var aes = Aes.Create();
            aes.Mode = CipherMode.CBC;
            aes.Padding = PaddingMode.None;
            return aes.CreateDecryptor(Key, Iv);
        }

        public void Dispose() {
            Rar5EncryptionRecord.Clear(Key);
            Rar5EncryptionRecord.Clear(Iv);
        }
    }
}

/// <summary>SHA-1 for the legacy RAR key derivation only. The platform's SHA-1 can't be used, because long key material is
/// replaced by words of the message schedule while it is hashed (Build/Archives/RarLegacy/RAR4-SUPPLEMENT.md, section 2.5).</summary>
internal sealed class RarLegacySha1 : IDisposable {
    private const int BlockSize = 64;
    private readonly uint[] _state = { 0x67452301, 0xefcdab89, 0x98badcfe, 0x10325476, 0xc3d2e1f0 };
    private readonly uint[] _schedule = new uint[80];
    private readonly byte[] _pending = new byte[BlockSize];
    private int _pendingLength;
    private long _length;

    internal void Append(byte[] data, int offset, int count) {
        _length += count;
        while (count > 0) {
            int take = Math.Min(count, BlockSize - _pendingLength);
            for (int i = 0; i < take; i++) _pending[_pendingLength + i] = data[offset + i];
            _pendingLength += take;
            offset += take;
            count -= take;
            if (_pendingLength != BlockSize) continue;
            Compress(_pending, 0);
            _pendingLength = 0;
        }
    }

    /// <summary>Appends the key material of one round. A block taken wholly from inside it, after the bytes that complete the
    /// pending block, is replaced by the last sixteen schedule words of that block, least significant byte first.</summary>
    internal void AppendAndMix(byte[] material) {
        int position = Math.Min(material.Length, BlockSize - _pendingLength);
        Append(material, 0, position);
        for (; position + BlockSize <= material.Length; position += BlockSize) {
            Compress(material, position);
            _length += BlockSize;
            for (int i = 0; i < 16; i++) {
                uint word = _schedule[64 + i];
                int at = position + 4 * i;
                material[at] = (byte)word;
                material[at + 1] = (byte)(word >> 8);
                material[at + 2] = (byte)(word >> 16);
                material[at + 3] = (byte)(word >> 24);
            }
        }
        Append(material, position, material.Length - position);
    }

    /// <summary>Returns the digest of the message so far and leaves the running computation unchanged.</summary>
    internal byte[] Digest() {
        var state = (uint[])_state.Clone();
        var pending = (byte[])_pending.Clone();
        int pendingLength = _pendingLength;
        long length = _length;
        var padding = new byte[(pendingLength < 56 ? 56 : 120) - pendingLength + 8];
        padding[0] = 0x80;
        for (int i = 0; i < 8; i++) padding[padding.Length - 1 - i] = (byte)((8 * length) >> (8 * i));
        Append(padding, 0, padding.Length);
        var digest = new byte[20];
        for (int i = 0; i < digest.Length; i++) digest[i] = (byte)(_state[i / 4] >> (24 - 8 * (i % 4)));
        state.CopyTo(_state, 0);
        pending.CopyTo(_pending, 0);
        Rar5EncryptionRecord.Clear(pending);
        Array.Clear(state, 0, state.Length);
        _pendingLength = pendingLength;
        _length = length;
        return digest;
    }

    private void Compress(byte[] block, int offset) {
        uint[] w = _schedule;
        for (int i = 0; i < 16; i++, offset += 4)
            w[i] = (uint)(block[offset] << 24 | block[offset + 1] << 16 | block[offset + 2] << 8 | block[offset + 3]);
        for (int i = 16; i < w.Length; i++) {
            uint word = w[i - 3] ^ w[i - 8] ^ w[i - 14] ^ w[i - 16];
            w[i] = word << 1 | word >> 31;
        }
        uint a = _state[0], b = _state[1], c = _state[2], d = _state[3], e = _state[4];
        for (int i = 0; i < w.Length; i++) {
            uint mix = i < 20 ? (d ^ (b & (c ^ d))) + 0x5a827999
                : i < 40 ? (b ^ c ^ d) + 0x6ed9eba1
                : i < 60 ? ((b & c) | (d & (b | c))) + 0x8f1bbcdc
                : (b ^ c ^ d) + 0xca62c1d6;
            uint next = (a << 5 | a >> 27) + mix + e + w[i];
            e = d;
            d = c;
            c = b << 30 | b >> 2;
            b = a;
            a = next;
        }
        _state[0] += a;
        _state[1] += b;
        _state[2] += c;
        _state[3] += d;
        _state[4] += e;
    }

    public void Dispose() {
        Array.Clear(_state, 0, _state.Length);
        Array.Clear(_schedule, 0, _schedule.Length);
        Rar5EncryptionRecord.Clear(_pending);
    }
}
