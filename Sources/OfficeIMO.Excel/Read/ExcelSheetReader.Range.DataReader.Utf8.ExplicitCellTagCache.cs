#if NET8_0_OR_GREATER
using System.Buffers;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelSheetReader {
        private sealed partial class ExcelUtf8RangeRowSource {
            private const int MaximumCachedTagColumns = 256;
            // A column whose tags keep changing stops replacing its entry after this many tags.
            private const int MaximumCachedTagReplacements = 16;
            private Utf8ExplicitCellTagCacheEntry[]? _explicitCellTagCache;

            /// <summary>
            /// Holds the last start tag with an explicit reference for each projected column. In ordinary sheets only
            /// the row number changes from one row to the next, so the rest is compared instead of parsed again.
            /// Entries hold the tag's bytes, never offsets, so they survive a moved worksheet window.
            /// </summary>
            private Utf8ExplicitCellTagCacheEntry[]? GetExplicitCellTagCache() {
                if (_explicitCellTagCache != null) return _explicitCellTagCache;
                if (_worksheetPrefixLength != 0 && _prefixedCellTags == null || _fieldCount > MaximumCachedTagColumns) return null;
                Utf8ExplicitCellTagCacheEntry[] cache = ArrayPool<Utf8ExplicitCellTagCacheEntry>.Shared.Rent(_fieldCount);
                Array.Clear(cache, 0, _fieldCount);
                return _explicitCellTagCache = cache;
            }

            private void ReturnExplicitCellTagCache() {
                if (_explicitCellTagCache == null) return;
                ArrayPool<Utf8ExplicitCellTagCacheEntry>.Shared.Return(_explicitCellTagCache);
                _explicitCellTagCache = null;
            }

            /// <summary>Matches a cached tag around its row number and moves past it.</summary>
            private bool TryReadCachedCellStartTag(ref int position, in Utf8ExplicitCellTagCacheEntry cached) {
                // Both loads below stay inside the document: 16 bytes, at most seven row digits, 16 bytes.
                if (cached.SuffixLength == 0 || position > _length - 40) return false;
                ref byte start = ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(_buffer!), position);
                if ((Vector128.LoadUnsafe(ref start) & cached.PrefixMask) != cached.Prefix) return false;
                int cursor = cached.PrefixLength;
                int digits = 0;
                while ((uint)(Unsafe.Add(ref start, cursor) - '0') <= 9) {
                    if (++digits > 7) return false;
                    cursor++;
                }
                if (digits == 0
                    || (Vector128.LoadUnsafe(ref start, (nuint)cursor) & cached.SuffixMask) != cached.Suffix) return false;
                position += cursor + cached.SuffixLength;
                return true;
            }

            private void CacheExplicitCellTag(ref Utf8ExplicitCellTagCacheEntry entry, int start, int end,
                Utf8CellKind kind, int styleIndex, bool isEmpty, byte encodedKind, bool dateStylesEnabled) {
                if (entry.Replacements >= MaximumCachedTagReplacements) return;
                ReadOnlySpan<byte> tag = _buffer!.AsSpan(start, end - start);
                if (!tag.StartsWith(_prefixedCellTags == null ? "<c r=\""u8 : _prefixedCellTags.CellStart)) return;
                int referenceStart = 6 + _worksheetPrefixLength;
                FindRowNumber(tag, referenceStart, out int prefixLength, out int suffixStart);
                ReadOnlySpan<byte> suffix = tag.Slice(suffixStart);
                // An empty attribute value is reported for every cell, so such tags are always parsed.
                if (prefixLength == referenceStart || prefixLength > 16 || suffixStart == prefixLength || suffix.Length is 0 or > 16
                    || suffix.IndexOf("=\"\""u8) >= 0) return;

                Span<byte> bytes = stackalloc byte[16];
                Span<byte> mask = stackalloc byte[16];
                bytes.Clear();
                mask.Clear();
                tag.Slice(0, prefixLength).CopyTo(bytes);
                mask.Slice(0, prefixLength).Fill(0xFF);
                Vector128<byte> prefix = Vector128.Create<byte>(bytes);
                Vector128<byte> prefixMask = Vector128.Create<byte>(mask);
                bytes.Clear();
                suffix.CopyTo(bytes);
                mask.Clear();
                mask.Slice(0, suffix.Length).Fill(0xFF);
                entry = new Utf8ExplicitCellTagCacheEntry {
                    Prefix = prefix,
                    PrefixMask = prefixMask,
                    PrefixLength = (byte)prefixLength,
                    Suffix = Vector128.Create<byte>(bytes),
                    SuffixMask = Vector128.Create<byte>(mask),
                    SuffixLength = (byte)suffix.Length,
                    Kind = kind,
                    StyleIndex = styleIndex,
                    IsEmpty = isEmpty,
                    EncodedKind = encodedKind,
                    DateStylesEnabled = dateStylesEnabled,
                    Replacements = (byte)(entry.Replacements + 1)
                };
            }

            // Apart from the stack buffers above: together they would make the JIT optimize the method on first use.
            private static void FindRowNumber(ReadOnlySpan<byte> tag, int referenceStart, out int start, out int end) {
                start = referenceStart;
                while (start < tag.Length && (uint)((tag[start] | 0x20) - 'a') < 26) start++;
                end = start;
                while (end < tag.Length && (uint)(tag[end] - '0') <= 9) end++;
            }

            private struct Utf8ExplicitCellTagCacheEntry {
                internal Vector128<byte> Suffix;
                internal Vector128<byte> SuffixMask;
                internal Vector128<byte> Prefix;
                internal Vector128<byte> PrefixMask;
                internal int StyleIndex;
                internal Utf8CellKind Kind;
                internal byte PrefixLength;
                internal byte SuffixLength;
                internal byte EncodedKind;
                internal byte Replacements;
                internal bool IsEmpty;
                internal bool DateStylesEnabled;
            }
        }
    }
}
#endif
