using OfficeIMO.Core.Internal;
using System.Runtime.CompilerServices;
#if NET8_0_OR_GREATER
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Archives;

internal static class ArchiveBuffers {
    /// <summary>A buffer that the caller fills before anything reads it, so it needn't be cleared first.</summary>
    internal static byte[] Allocate(int length) => Allocate<byte>(length);

    /// <inheritdoc cref="Allocate(int)"/>
    internal static T[] Allocate<T>(int length) {
#if NET8_0_OR_GREATER
        return length == 0 ? Array.Empty<T>() : GC.AllocateUninitializedArray<T>(length);
#else
        return length == 0 ? Array.Empty<T>() : new T[length];
#endif
    }

    /// <summary>Whether <paramref name="source"/> is memory that is held in <paramref name="array"/>, so that writing to the
    /// array would change what is still to be read.</summary>
    internal static bool IsReadBy(Stream source, byte[] array) {
        while (source is SeekableReadWindowStream window) source = window.Source;
        if (source is not MemoryStream memory) return false;
        if (memory.TryGetBuffer(out ArraySegment<byte> own)) return ReferenceEquals(own.Array, array);
        // A derived stream can write anything, so it counts as shared.
        if (memory.GetType() != typeof(MemoryStream)) return true;
        // A stream that keeps its buffer to itself still passes it on when it writes itself out.
        var probe = new ArrayProbe(array);
        memory.WriteTo(probe);
        return probe.Found;
    }

    private sealed class ArrayProbe(byte[] array) : OfficeForwardWriteStream {
        internal bool Found { get; private set; }
        public override void Write(byte[] buffer, int offset, int count) => Found |= ReferenceEquals(buffer, array);
        public override void Flush() { }
    }

    /// <summary>Copies 16 bytes.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    internal static void Copy16(ref byte source, ref byte target) {
#if NET8_0_OR_GREATER
        Unsafe.WriteUnaligned(ref target, Unsafe.ReadUnaligned<Vector128<byte>>(ref source));
#else
        ulong first = Unsafe.ReadUnaligned<ulong>(ref source), second = Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref source, 8));
        Unsafe.WriteUnaligned(ref target, first);
        Unsafe.WriteUnaligned(ref Unsafe.Add(ref target, 8), second);
#endif
    }

    /// <summary>Repeats <paramref name="count"/> bytes of decoded history from <paramref name="distance"/> bytes back. Where the
    /// buffer has room, up to 15 bytes past the copy are overwritten; nothing decoded can be there yet.</summary>
    internal static void CopyMatch(byte[] history, int target, int distance, int count) {
        int source = target - distance;
#if NET8_0_OR_GREATER
        if (distance >= 8 && source >= 0 && count <= history.Length - 16 - target) {
            ref byte output = ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(history), target);
            ref byte input = ref Unsafe.Subtract(ref output, distance);
            // A distance of at least the word size never reads a word that is still being written.
            if (distance >= 16) {
                for (nint offset = 0; offset < count; offset += 16)
                    Unsafe.WriteUnaligned(ref Unsafe.Add(ref output, offset), Unsafe.ReadUnaligned<Vector128<byte>>(ref Unsafe.Add(ref input, offset)));
            } else {
                for (nint offset = 0; offset < count; offset += 8)
                    Unsafe.WriteUnaligned(ref Unsafe.Add(ref output, offset), Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref input, offset)));
            }
            return;
        }
#endif
        if (distance >= count) Buffer.BlockCopy(history, source, history, target, count);
        else if (distance == 1) new Span<byte>(history, target, count).Fill(history[source]);
        else for (int index = 0; index < count; index++) history[target + index] = history[source + index];
    }
}
