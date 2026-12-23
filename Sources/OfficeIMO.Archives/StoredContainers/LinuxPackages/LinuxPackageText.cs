using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Archives.LinuxPackages;

/// <summary>Text decoding shared by the RPM and Debian readers.</summary>
internal static class LinuxPackageText {
    private static readonly UTF8Encoding StrictUtf8 = new(false, true);
    private static readonly Encoding Latin1 = Encoding.GetEncoding(28591);

    /// <summary>Decodes descriptive text. Old packages predate the UTF-8 rule, and Latin-1 keeps every byte visible.</summary>
    internal static string Decode(byte[] data, int start, int count) {
        try { return StrictUtf8.GetString(data, start, count); }
        catch (DecoderFallbackException) { return Latin1.GetString(data, start, count); }
    }

    /// <summary>Decodes a member name, which has to be exact because it selects a file.</summary>
    internal static string DecodeName(byte[] data, int start, int count, string format, long offset) {
        try { return StrictUtf8.GetString(data, start, count); }
        catch (DecoderFallbackException error) { throw ArchiveCorruption.Create(format, offset, "a UTF-8 file name", error); }
    }

    /// <summary>The one spelling a payload member and the metadata share: no leading "./" or "/", no trailing "/".</summary>
    internal static string FileKey(string path) {
        int start = 0;
        while (start < path.Length) {
            if (path[start] == '/') start++;
            else if (path[start] == '.' && (start + 1 == path.Length || path[start + 1] == '/')) start++;
            else break;
        }
        return path.Substring(start).TrimEnd('/');
    }
}

/// <summary>A declared hash value and its algorithm.</summary>
internal sealed class PackageHash {
    private readonly byte[] _value;

    internal PackageHash(string algorithm, byte[] value) { Algorithm = algorithm; _value = value; }

    internal string Algorithm { get; }
    /// <summary>Whether this platform provides the algorithm.</summary>
    internal bool IsSupported {
        get {
            using IncrementalHash? probe = Start();
            return probe != null;
        }
    }

    /// <summary>Parses a hexadecimal value of the algorithm's exact length, or returns null.</summary>
    internal static PackageHash? Parse(string algorithm, string text) {
        if (text.Length != Size(algorithm) * 2) return null;
        var value = new byte[text.Length / 2];
        for (int i = 0; i < text.Length; i++) {
            int digit = text[i] switch {
                >= '0' and <= '9' => text[i] - '0',
                >= 'a' and <= 'f' => text[i] - 'a' + 10,
                >= 'A' and <= 'F' => text[i] - 'A' + 10,
                _ => -1
            };
            if (digit < 0) return null;
            value[i >> 1] = (byte)(value[i >> 1] << 4 | digit);
        }
        return new PackageHash(algorithm, value);
    }

    internal static int Size(string algorithm) => algorithm switch {
        "MD5" => 16, "SHA1" => 20, "SHA224" => 28, "SHA256" or "SHA3-256" => 32, "SHA384" => 48, "SHA512" or "SHA3-512" => 64,
        _ => throw new ArgumentOutOfRangeException(nameof(algorithm))
    };

    /// <summary>Starts hashing, or returns null when the platform lacks the algorithm: SHA-3 on older systems, SHA-224
    /// everywhere, MD5 under a FIPS policy.</summary>
    internal IncrementalHash? Start() {
        try { return IncrementalHash.CreateHash(new HashAlgorithmName(Algorithm)); }
        catch (Exception error) when (error is CryptographicException or PlatformNotSupportedException or InvalidOperationException
            or System.Reflection.TargetInvocationException) { return null; }
    }

    internal bool IsSameAs(PackageHash? other) => other != null && Algorithm == other.Algorithm && _value.AsSpan().SequenceEqual(other._value);

    internal bool Matches(IncrementalHash hash) => hash.GetHashAndReset().AsSpan().SequenceEqual(_value);

    internal OfficeInvalidFileException Mismatch(string subject) =>
        ArchiveCorruption.Create(subject + " does not match its declared " + Algorithm + " digest.");
}

/// <summary>Reads one member and checks its declared digest once the last byte was returned.</summary>
internal sealed class PackageHashReadStream : Stream {
    private readonly Stream _source;
    private readonly PackageHash _expected;
    private readonly string _name;
    private readonly long _length;
    private IncrementalHash? _hash;
    private long _position;

    private PackageHashReadStream(Stream source, PackageHash expected, IncrementalHash hash, long length, string name) {
        _source = source; _expected = expected; _hash = hash; _length = length; _name = name;
        if (length == 0) Finish();
    }

    /// <summary>Wraps the member, or returns it unchanged when the platform lacks the algorithm.</summary>
    internal static Stream Create(Stream source, PackageHash expected, long length, string name) =>
        expected.Start() is { } hash ? new PackageHashReadStream(source, expected, hash, length, name) : source;

    public override int Read(byte[] buffer, int offset, int count) {
        int read = _source.Read(buffer, offset, count);
        if (read <= 0) return read;
        _hash?.AppendData(buffer, offset, read);
        _position += read;
        if (_position == _length) Finish();
        return read;
    }

    private void Finish() {
        using IncrementalHash? hash = _hash;
        _hash = null;
        if (hash != null && !_expected.Matches(hash)) throw _expected.Mismatch("The member " + _name);
    }

    public override bool CanRead => true;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => _length;
    public override long Position { get => _position; set => throw new NotSupportedException(); }
    public override void Flush() { }
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    protected override void Dispose(bool disposing) {
        if (disposing) { _hash?.Dispose(); _source.Dispose(); }
        base.Dispose(disposing);
    }
}
