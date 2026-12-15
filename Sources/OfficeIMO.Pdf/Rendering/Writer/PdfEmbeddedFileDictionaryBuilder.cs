using System.Globalization;
using System.Security.Cryptography;

namespace OfficeIMO.Pdf;

internal static class PdfEmbeddedFileDictionaryBuilder {
    internal static string BuildEmbeddedFileStreamDictionary(PdfEmbeddedFile file, byte[] data, bool omitUndatedParameters = false) {
        Guard.NotNull(file, nameof(file));
        Guard.NotNullOrEmpty(data, nameof(data));
        int length = data.Length;

        var sb = new StringBuilder();
        sb.Append("<< /Type /EmbeddedFile");
        if (!string.IsNullOrWhiteSpace(file.ContentType)) {
            sb.Append(" /Subtype /")
                .Append(PdfSyntaxEscaper.Name(file.ContentType!));
        }

        sb.Append(" /Length ")
            .Append(length.ToString(CultureInfo.InvariantCulture));
        // Associated files do not require Params. If present, PDF 2.0 requires ModDate;
        // omit the optional dictionary rather than inventing a source modification date.
        if (omitUndatedParameters && !file.ModificationDate.HasValue) {
            return sb.Append(" >>").ToString();
        }
        sb.Append(" /Params << /Size ")
            .Append(length.ToString(CultureInfo.InvariantCulture))
            .Append(" /CheckSum ")
            .Append(PdfSyntaxEscaper.HexString(ComputePdfEmbeddedFileChecksum(data)))
            ;
        if (file.CreationDate.HasValue) sb.Append(" /CreationDate ").Append(PdfSyntaxEscaper.TextString(FormatPdfDate(file.CreationDate.Value)));
        if (file.ModificationDate.HasValue) sb.Append(" /ModDate ").Append(PdfSyntaxEscaper.TextString(FormatPdfDate(file.ModificationDate.Value)));
        sb.Append(" >>").Append(" >>");
        return sb.ToString();
    }

    internal static string BuildFileSpecificationObject(PdfEmbeddedFile file, int embeddedFileObjectId) {
        Guard.NotNull(file, nameof(file));

        var sb = new StringBuilder();
        sb.Append("<< /Type /Filespec /F ")
            .Append(PdfSyntaxEscaper.TextString(file.FileName))
            .Append(" /UF ")
            .Append(PdfSyntaxEscaper.TextString(file.FileName))
            .Append(" /EF << /F ")
            .Append(PdfSyntaxEscaper.IndirectReference(embeddedFileObjectId))
            .Append(" /UF ")
            .Append(PdfSyntaxEscaper.IndirectReference(embeddedFileObjectId))
            .Append(" >> /AFRelationship /")
            .Append(GetRelationshipName(file.Relationship));

        if (file.Description != null) {
            sb.Append(" /Desc ")
                .Append(PdfSyntaxEscaper.TextString(file.Description));
        }

        sb.Append(" >>\n");
        return sb.ToString();
    }

    internal static string BuildEmbeddedFilesNameTree(IReadOnlyList<(string FileName, int FileSpecId)> files) {
        Guard.NotNull(files, nameof(files));
        if (files.Count == 0) {
            throw new ArgumentException("PDF embedded files name tree requires at least one file.", nameof(files));
        }

        var fileNames = new HashSet<string>(StringComparer.Ordinal);
        var sortedFiles = new List<(byte[] KeyBytes, int FileSpecId)>(files.Count);
        foreach ((string fileName, int fileSpecId) in files) {
            Guard.NotNullOrWhiteSpace(fileName, nameof(files));
            if (!fileNames.Add(fileName)) {
                throw new ArgumentException("PDF embedded files name tree names must be unique.", nameof(files));
            }

            sortedFiles.Add((PdfTextString.Encode(fileName), fileSpecId));
        }

        sortedFiles.Sort((left, right) => PdfNameTreeKeyComparer.Instance.Compare(left.KeyBytes, right.KeyBytes));

        var sb = new StringBuilder();
        sb.Append("<< /Names [");
        foreach ((byte[] keyBytes, int fileSpecId) in sortedFiles) {
            sb.Append(PdfSyntaxEscaper.HexString(keyBytes))
                .Append(' ')
                .Append(PdfSyntaxEscaper.IndirectReference(fileSpecId))
                .Append(' ');
        }

        if (sb[sb.Length - 1] == ' ') {
            sb.Length--;
        }

        sb.Append("] >>\n");
        return sb.ToString();
    }

    internal static string GetRelationshipName(PdfAssociatedFileRelationship relationship) {
        Guard.AssociatedFileRelationship(relationship, nameof(relationship));
        return relationship switch {
            PdfAssociatedFileRelationship.Source => "Source",
            PdfAssociatedFileRelationship.Data => "Data",
            PdfAssociatedFileRelationship.Alternative => "Alternative",
            PdfAssociatedFileRelationship.Supplement => "Supplement",
            PdfAssociatedFileRelationship.C2paManifest => "C2PA_Manifest",
            _ => "Unspecified"
        };
    }

    #pragma warning disable CA5351, CA1850 // PDF embedded-file /CheckSum is a deterministic file-identification checksum, not a security boundary; use Create for net472.
    private static byte[] ComputePdfEmbeddedFileChecksum(byte[] data) {
        using (MD5 md5 = MD5.Create()) {
            return md5.ComputeHash(data);
        }
    }
    #pragma warning restore CA5351, CA1850

    private static string FormatPdfDate(DateTimeOffset value) {
        string sign = value.Offset < TimeSpan.Zero ? "-" : "+";
        TimeSpan offset = value.Offset.Duration();
        return "D:" + value.ToString("yyyyMMddHHmmss", CultureInfo.InvariantCulture) + sign + offset.Hours.ToString("00", CultureInfo.InvariantCulture) + "'" + offset.Minutes.ToString("00", CultureInfo.InvariantCulture) + "'";
    }
}
