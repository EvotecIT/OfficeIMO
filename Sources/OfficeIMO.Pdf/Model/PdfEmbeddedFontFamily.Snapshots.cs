using System.Runtime.CompilerServices;

namespace OfficeIMO.Pdf;

public sealed partial class PdfEmbeddedFontFamily {
    // Repeated family construction from one live caller array should retain the
    // same private snapshot, allowing the weak font-program cache to reuse parsing.
    // Retain only the latest requested family name so name variants cannot keep
    // earlier parsing contexts alive through a shared snapshot's cache bucket.
    // Values never reference their caller key; releasing it also releases this reuse.
    private static readonly ConditionalWeakTable<byte[], FaceSnapshot> FaceSnapshots = new();

    // Remembers which other immutable array held the same bytes as an immutable face.
    private static readonly ConditionalWeakTable<byte[], EqualFace> EqualFaces = new();

    /// <summary>
    /// Creates a family from face arrays that never change after they are created, such as the snapshots of a loaded
    /// font face. The arrays share snapshots like caller arrays do, without comparing every byte for each document.
    /// </summary>
    internal static PdfEmbeddedFontFamily FromImmutableFaces(string familyName, byte[] regular, byte[] bold, byte[] italic, byte[] boldItalic) {
        Guard.NotNullOrWhiteSpace(familyName, nameof(familyName));
        return FromOwnedFaces(familyName, Snapshot(regular, nameof(regular)), Snapshot(bold, nameof(bold)),
            Snapshot(italic, nameof(italic)), Snapshot(boldItalic, nameof(boldItalic)));

        byte[] Snapshot(byte[] face, string parameter) {
            Guard.NotNullOrEmpty(face, parameter);
            PdfFontInput.EnsureWithinLimit(face.LongLength);
            return SnapshotFace(face, familyName, immutable: true);
        }
    }

    /// <summary>
    /// Whether the regular face holds the same bytes as <paramref name="immutableFace"/>, an array that never changes.
    /// The last array found equal is remembered, so repeated documents compare the whole font once.
    /// </summary>
    internal bool HasSameRegularFace(byte[] immutableFace) {
        if (ReferenceEquals(_regular, immutableFace)) return true;
        if (_regular.Length != immutableFace.Length) return false;
        EqualFace equal = EqualFaces.GetValue(_regular, static _ => new EqualFace());
        if (equal.Other is { } known && known.TryGetTarget(out byte[]? other) && ReferenceEquals(other, immutableFace)) return true;
        if (!MatchesCaller(_regular, immutableFace)) return false;
        equal.Other = new WeakReference<byte[]>(immutableFace);
        return true;
    }

    private static byte[] SnapshotFace(byte[] caller, string requestedFamilyName, bool immutable = false) {
        FaceSnapshot snapshot = FaceSnapshots.GetValue(caller, static _ => new FaceSnapshot());
        lock (snapshot) {
            byte[]? previous = snapshot.Data;
            if (previous == null || !string.Equals(snapshot.RequestedFamilyName, requestedFamilyName, StringComparison.Ordinal)
                || !immutable && !MatchesCaller(previous, caller)) {
                // The caller can edit or reuse its buffer between constructions.
                // Never expose that buffer or change an earlier family's snapshot.
                snapshot.Data = (byte[])caller.Clone();
                snapshot.RequestedFamilyName = requestedFamilyName;
            }
            return snapshot.Data!;
        }
    }

    private static bool MatchesCaller(byte[] snapshot, byte[] caller) {
#if NET8_0_OR_GREATER
        return snapshot.AsSpan().SequenceEqual(caller);
#else
        // Older supported targets do not require a span compatibility package. Compare eight bytes at a time:
        // a font is hundreds of kilobytes and this runs for every family constructed from the same array.
        if (snapshot.Length != caller.Length) return false;
        unsafe {
            fixed (byte* left = snapshot, right = caller) {
                int index = 0;
                for (int words = snapshot.Length / 8; words > 0; words--, index += 8) {
                    if (*(ulong*)(left + index) != *(ulong*)(right + index)) return false;
                }
                for (; index < snapshot.Length; index++) {
                    if (left[index] != right[index]) return false;
                }
            }
        }
        return true;
#endif
    }

    private sealed class EqualFace {
        // Replaced as a whole, so concurrent documents read either answer safely.
        internal volatile WeakReference<byte[]>? Other;
    }

    private sealed class FaceSnapshot {
        internal byte[]? Data { get; set; }
        internal string? RequestedFamilyName { get; set; }
    }
}
