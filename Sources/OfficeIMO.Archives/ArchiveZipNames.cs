using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives {

    /// <summary>Decodes declared ZIP names deterministically without registering a global code-page provider.</summary>
    internal static class ArchiveZipNames {
        private static readonly UTF8Encoding StrictUtf8 = new(false, true);

        internal static string Decode(OfficeArchiveSafety.ZipCentralDirectoryRecord record, int? legacyCodePage) =>
            Decode(record.NameBytes, record.Flags, legacyCodePage, "name", record.CentralExtra);

        /// <summary>The name to list a member under. A name that cannot be decoded is shown in the ZIP default, code page 437,
        /// with a diagnostic, so one such member does not hide the others.</summary>
        internal static string List(OfficeArchiveSafety.ZipCentralDirectoryRecord record, int? legacyCodePage, out ArchiveDiagnostic? problem) =>
            List(record.NameBytes, record.Flags, legacyCodePage, record.CentralExtra, out problem);

        internal static string List(byte[] name, ushort flags, int? legacyCodePage, byte[] extraField, out ArchiveDiagnostic? problem) {
            problem = null;
            try {
                return Decode(name, flags, legacyCodePage, "name", extraField);
            } catch (NotSupportedException error) when (!legacyCodePage.HasValue) {
                problem = new ArchiveDiagnostic(UnknownEncoding, error.Message);
                return OfficeCodePages.GetEncoding(437).GetString(name);
            }
        }

        /// <summary>Diagnostic code for a member whose name needs <see cref="ArchiveReaderOptions.ZipLegacyCodePage"/>.</summary>
        internal const string UnknownEncoding = "ZIP_NAME_ENCODING";

        /// <summary>Uses the UTF-8 flag first, then an Info-ZIP Unicode Path field whose CRC-32 matches the raw name,
        /// then ASCII, then <paramref name="legacyCodePage"/>. Without one, unflagged bytes that are valid UTF-8 are read as
        /// UTF-8, which many tools write without the flag.</summary>
        internal static string Decode(byte[] bytes, ushort flags, int? legacyCodePage, string field, byte[]? extraField = null) {
            try {
                if ((flags & 0x0800) != 0) return StrictUtf8.GetString(bytes);
                // A matching Unicode Path field is authoritative even when the fallback name is plain ASCII.
                if (extraField != null && field == "name" &&
                    OfficeZipUnicodeExtraFields.TryReadUnicodePath(extraField, bytes, out string? unicodeName)) return unicodeName!;
                bool ascii = true;
                foreach (byte value in bytes) if (value > 127) { ascii = false; break; }
                if (ascii) return Encoding.ASCII.GetString(bytes);
                if (!legacyCodePage.HasValue) {
                    try { return StrictUtf8.GetString(bytes); }
                    catch (DecoderFallbackException) {
                        throw new NotSupportedException($"A ZIP {field} is not UTF-8 and does not say its encoding. Set ZipLegacyCodePage to the code page it was written in.");
                    }
                }
                int codePage = legacyCodePage.Value;
                if (codePage == 65001) return StrictUtf8.GetString(bytes);
                return OfficeCodePages.GetEncoding(codePage, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback).GetString(bytes);
            } catch (DecoderFallbackException error) { throw ArchiveCorruption.Create($"Invalid ZIP {field} bytes for the selected encoding.", error); }
            catch (ArgumentException error) { throw new NotSupportedException($"Unsupported ZIP {field} encoding.", error); }
        }
    }
}
