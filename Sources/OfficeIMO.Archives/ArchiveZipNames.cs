using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives {

    /// <summary>Decodes declared ZIP names deterministically without registering a global code-page provider.</summary>
    internal static class ArchiveZipNames {
        private static readonly UTF8Encoding StrictUtf8 = new(false, true);

        internal static string Decode(OfficeArchiveSafety.ZipCentralDirectoryRecord record, int? legacyCodePage) =>
            Decode(record.NameBytes, record.Flags, legacyCodePage, "name", record.CentralExtra);

        /// <summary>Uses the UTF-8 flag first, then an Info-ZIP Unicode Path field whose CRC-32 matches the raw name,
        /// then ASCII, then <paramref name="legacyCodePage"/> for unflagged non-ASCII bytes.</summary>
        internal static string Decode(byte[] bytes, ushort flags, int? legacyCodePage, string field, byte[]? extraField = null) {
            try {
                if ((flags & 0x0800) != 0) return StrictUtf8.GetString(bytes);
                // A matching Unicode Path field is authoritative even when the fallback name is plain ASCII.
                if (extraField != null && field == "name" &&
                    OfficeZipUnicodeExtraFields.TryReadUnicodePath(extraField, bytes, out string? unicodeName)) return unicodeName!;
                bool ascii = true;
                foreach (byte value in bytes) if (value > 127) { ascii = false; break; }
                if (ascii) return Encoding.ASCII.GetString(bytes);
                if (!legacyCodePage.HasValue) throw new NotSupportedException($"An unflagged non-ASCII ZIP {field} requires an explicit ZipLegacyCodePage.");
                int codePage = legacyCodePage.Value;
                if (codePage == 65001) return StrictUtf8.GetString(bytes);
                return OfficeCodePages.GetEncoding(codePage, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback).GetString(bytes);
            } catch (DecoderFallbackException error) { throw ArchiveCorruption.Create($"Invalid ZIP {field} bytes for the selected encoding.", error); }
            catch (ArgumentException error) { throw new NotSupportedException($"Unsupported ZIP {field} encoding.", error); }
        }
    }
}
