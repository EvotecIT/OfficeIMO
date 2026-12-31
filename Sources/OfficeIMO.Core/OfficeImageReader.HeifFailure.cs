using OfficeIMO.Drawing;

namespace OfficeIMO;

public static partial class OfficeImageReader {
    private const int MaximumFailureBoxes = 4096;

    /// <summary>Creates the finding for an AVIF or HEIC picture that a web page keeps as it is, or returns null when nothing needs saying.</summary>
    /// <remarks>
    /// Only the container is read. The coded pixels are not decoded, so damage in them alone is not found here. Browsers
    /// show more than OfficeIMO decodes, animations among it, so only a file no browser can show counts as a loss.
    /// </remarks>
    internal static OfficeDiagnostic? CreateBrowserPictureDiagnostic(byte[] bytes, string source, CancellationToken cancellationToken) {
        if (!IsHeifPicture(bytes, cancellationToken)) return null;
        if (!TryIdentifyByContent(bytes, null, cancellationToken, out _)) {
            (HeifFailure kind, string message) = InspectHeifFailure(bytes, cancellationToken);
            if (kind is HeifFailure.CutShort or HeifFailure.UnknownCoding)
                return OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning, OfficeDiagnosticCodes.ImageSourceDecodeOmitted,
                    "The picture was written unchanged, but browsers cannot show it. " + message, source, OfficeConversionLossKind.Omission);
        }
        return HasAvifSignature(bytes, cancellationToken) ? null : OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Information,
            "image-browser-support-limited",
            "The HEIC picture was written unchanged. Safari shows HEIC pictures; other browsers leave them out.", source, OfficeConversionLossKind.None);
    }

    /// <summary>Says why an AVIF or HEIC picture that failed to decode did so, or returns null for another format.</summary>
    internal static string? DescribeHeifFailure(byte[] bytes, CancellationToken cancellationToken) =>
        IsHeifPicture(bytes, cancellationToken) ? InspectHeifFailure(bytes, cancellationToken).Message : null;

    private enum HeifFailure { CutShort, UnknownCoding, Unsupported }

    private static (HeifFailure Kind, string Message) InspectHeifFailure(byte[] bytes, CancellationToken cancellationToken) {
        bool avif = HasAvifSignature(bytes, cancellationToken), sequence = false;
        string name = avif ? "AVIF" : "HEIC";
        string? coding = null, damagedBox = null;
        foreach (HeifBox box in ReadHeifBoxes(bytes, 0, bytes.Length, cancellationToken)) {
            // Missing data is reported first, so that it is not taken for something else.
            if (box.CutShort) return (HeifFailure.CutShort, $"The {name} file is cut short or damaged: it ends before its '{box.Type}' data is complete.");
            sequence |= box.Type == "moov";
            if (box.Type == "meta") coding ??= ReadHeifPictureCoding(bytes, box, ref damagedBox, cancellationToken);
        }
        if (damagedBox != null) return (HeifFailure.CutShort, $"The {name} file is cut short or damaged: its '{damagedBox}' data is not complete.");
        if (coding != null && coding != (avif ? "av01" : "hvc1"))
            // Safari also reads HEIF files with the older codings.
            return (coding is "av01" or "hvc1" or "hev1" or "avc1" or "jpeg" ? HeifFailure.Unsupported : HeifFailure.UnknownCoding,
                $"The {name} picture uses {DescribeHeifCoding(coding)}, which is not supported.");
        return (HeifFailure.Unsupported, sequence && (avif || coding == null)
            ? $"The {name} file is an animation or image sequence, which is not supported."
            : $"The {name} picture is damaged, uses a feature that is not supported, or exceeds the decoding limits.");
    }

    private static bool IsHeifPicture(byte[] bytes, CancellationToken cancellationToken) =>
        HasAvifSignature(bytes, cancellationToken) || HasHeicSignature(bytes, cancellationToken);

    /// <summary>
    /// Returns the item type of the primary picture, or of the first tile when the picture is derived from others. A box
    /// that is longer than the one it is in is named in <paramref name="damagedBox"/>.
    /// </summary>
    private static string? ReadHeifPictureCoding(byte[] bytes, HeifBox meta, ref string? damagedBox, CancellationToken cancellationToken) {
        uint primary = 0;
        var types = new Dictionary<uint, string>();
        var sources = new Dictionary<uint, uint>();
        foreach (HeifBox box in ReadHeifBoxes(bytes, meta.Start + 4, meta.End, cancellationToken)) {
            if (box.CutShort) {
                damagedBox = box.Type;
                return null;
            }
            if (box.Type is not ("pitm" or "iinf" or "iref")) continue;
            if (box.End - box.Start < 4) return null;
            bool large = bytes[box.Start] != 0;
            int p = box.Start + 4;
            if (box.Type == "pitm") {
                if (!TryReadHeifId(bytes, ref p, box.End, large, out primary)) return null;
            } else if (box.Type == "iinf") {
                foreach (HeifBox item in ReadHeifBoxes(bytes, p + (large ? 4 : 2), box.End, cancellationToken)) {
                    if (item.CutShort) {
                        damagedBox = box.Type;
                        return null;
                    }
                    int q = item.Start + 4;
                    if (item.Type != "infe" || item.End - item.Start < 12 ||
                        !TryReadHeifId(bytes, ref q, item.End, bytes[item.Start] >= 3, out uint id) || q > item.End - 6) return null;
                    types[id] = GetAscii(bytes, q + 2, 4); // The protection index comes before the type.
                }
            } else if (box.Type == "iref") {
                foreach (HeifBox reference in ReadHeifBoxes(bytes, p, box.End, cancellationToken)) {
                    if (reference.CutShort) {
                        damagedBox = box.Type;
                        return null;
                    }
                    int q = reference.Start;
                    if (reference.Type != "dimg" || !TryReadHeifId(bytes, ref q, reference.End, large, out uint from)) continue;
                    q += 2;
                    if (TryReadHeifId(bytes, ref q, reference.End, large, out uint to)) sources[from] = to;
                }
            }
        }
        for (int depth = 0; depth < 16 && types.TryGetValue(primary, out string? type); depth++) {
            if (type is not ("grid" or "iden" or "iovl" or "tmap") || !sources.TryGetValue(primary, out primary)) return type;
        }
        return null;
    }

    private static string DescribeHeifCoding(string type) {
        string? name = type switch {
            "vvc1" => "H.266 (VVC)",
            "hvc1" or "hev1" => "H.265 (HEVC)",
            "avc1" => "H.264 (AVC)",
            "av01" => "AV1",
            "jpeg" => "JPEG",
            "j2k1" => "JPEG 2000",
            "unci" => "uncompressed",
            _ => null
        };
        var printable = new System.Text.StringBuilder(4);
        foreach (char character in type) printable.Append(character is > ' ' and < '\u007F' ? character : '?');
        return name == null ? $"the coding '{printable}'" : $"{name} coding ('{printable}')";
    }

    private static bool TryReadHeifId(byte[] bytes, ref int offset, int end, bool large, out uint id) {
        id = 0;
        int size = large ? 4 : 2;
        if (offset > end - size) return false;
        id = large ? ReadUInt32BigEndian(bytes, offset) : (uint)(bytes[offset] << 8 | bytes[offset + 1]);
        offset += size;
        return true;
    }

    /// <summary>Lists sibling boxes. A box that ends after its parent is listed last, up to the end of the parent.</summary>
    private static IEnumerable<HeifBox> ReadHeifBoxes(byte[] bytes, int start, int end, CancellationToken cancellationToken) {
        for (int offset = start, count = 0; offset < end && count < MaximumFailureBoxes; count++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (offset > end - 8) {
                yield return new HeifBox("box", end, end, cutShort: true);
                yield break;
            }
            string type = GetAscii(bytes, offset + 4, 4);
            ulong length = ReadUInt32BigEndian(bytes, offset);
            int header = length == 1 ? 16 : 8;
            if (length == 1 && offset <= end - 16) length = (ulong)ReadUInt32BigEndian(bytes, offset + 8) << 32 | ReadUInt32BigEndian(bytes, offset + 12);
            else if (length == 0) length = (ulong)(end - offset);
            if (length < (ulong)header || length > (ulong)(end - offset)) {
                yield return new HeifBox(type, Math.Min(offset + header, end), end, cutShort: true);
                yield break;
            }
            yield return new HeifBox(type, offset + header, offset + (int)length, cutShort: false);
            offset += (int)length;
        }
    }

    private readonly struct HeifBox {
        internal HeifBox(string type, int start, int end, bool cutShort) { Type = type; Start = start; End = end; CutShort = cutShort; }
        internal string Type { get; }
        internal int Start { get; }
        internal int End { get; }
        internal bool CutShort { get; }
    }
}
