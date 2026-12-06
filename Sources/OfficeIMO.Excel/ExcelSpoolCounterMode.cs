using System.Buffers.Binary;
using System.Numerics;
using System.Runtime.InteropServices;
using System.Security.Cryptography;

namespace OfficeIMO.Excel;

/// <summary>Applies the same AES counter-mode keystream when writing or replaying an append-only spool.</summary>
internal sealed class ExcelSpoolCounterMode : IDisposable {
    private const int BlockSize = 16;
    internal const int BatchSize = 64 * 1024;

    private readonly ICryptoTransform _encryptor;
    private readonly byte[] _counters = new byte[BatchSize];
    private readonly byte[] _keystream = new byte[BatchSize];
    private ulong _nextCounter;
    private int _keystreamOffset = BatchSize;

    internal ExcelSpoolCounterMode(Aes cipher) {
        byte[] iv = cipher.IV;
        _nextCounter = BinaryPrimitives.ReadUInt64BigEndian(iv.AsSpan(sizeof(ulong)));
        Span<ulong> words = MemoryMarshal.Cast<byte, ulong>(_counters.AsSpan());
        ulong nonce = MemoryMarshal.Read<ulong>(iv);
        for (int index = 0; index < words.Length; index += 2) words[index] = nonce;
        _encryptor = cipher.CreateEncryptor();
    }

    internal void Transform(ReadOnlySpan<byte> input, Span<byte> output) {
        while (!input.IsEmpty) {
            if (_keystreamOffset == BatchSize) FillKeystream();
            int count = Math.Min(input.Length, BatchSize - _keystreamOffset);
            Xor(input.Slice(0, count), _keystream.AsSpan(_keystreamOffset, count), output.Slice(0, count));
            _keystreamOffset += count;
            input = input.Slice(count);
            output = output.Slice(count);
        }
    }

    private void FillKeystream() {
        Span<ulong> words = MemoryMarshal.Cast<byte, ulong>(_counters.AsSpan());
        // With at most Int64.MaxValue bytes per spool, the 64-bit block index cannot repeat.
        ulong counter = _nextCounter;
        for (int index = 1; index < words.Length; index += BlockSize / sizeof(ulong)) {
            words[index] = BitConverter.IsLittleEndian ? BinaryPrimitives.ReverseEndianness(counter) : counter;
            counter = unchecked(counter + 1);
        }
        _nextCounter = counter;
        if (_encryptor.TransformBlock(_counters, 0, BatchSize, _keystream, 0) != BatchSize) {
            throw new CryptographicException("AES did not generate the complete worksheet spool keystream.");
        }
        _keystreamOffset = 0;
    }

    private static void Xor(ReadOnlySpan<byte> input, ReadOnlySpan<byte> mask, Span<byte> output) {
        var inputVectors = MemoryMarshal.Cast<byte, Vector<byte>>(input);
        var maskVectors = MemoryMarshal.Cast<byte, Vector<byte>>(mask);
        var outputVectors = MemoryMarshal.Cast<byte, Vector<byte>>(output);
        for (int index = 0; index < inputVectors.Length; index++) {
            outputVectors[index] = inputVectors[index] ^ maskVectors[index];
        }
        for (int index = inputVectors.Length * Vector<byte>.Count; index < input.Length; index++) {
            output[index] = (byte)(input[index] ^ mask[index]);
        }
    }

    public void Dispose() {
        _encryptor.Dispose();
        Array.Clear(_keystream, 0, _keystream.Length);
    }
}
