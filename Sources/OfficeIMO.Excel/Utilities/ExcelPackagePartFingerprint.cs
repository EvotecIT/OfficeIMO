using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using System.Security.Cryptography;
using System.Text;
using System.Xml;

namespace OfficeIMO.Excel.Utilities;

/// <summary>Fingerprints part content and relationship identities without materializing another XML string.</summary>
internal static class ExcelPackagePartFingerprint {
    internal static string Compute(ExcelPartRef part, bool includeContent = true, Action<XmlWriter>? writeContent = null,
        Func<ExcelPartRef, bool>? includeChildPart = null, bool includeContentType = true) {
        const string sharedStrings = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "sharedStrings";
        using var hash = SHA256.Create();
        using (var stream = new CryptoStream(Stream.Null, hash, CryptoStreamMode.Write)) {
            using (var text = new StreamWriter(stream, new UTF8Encoding(false), 4096, leaveOpen: true)) {
                if (includeContentType) text.Write(part.ContentType);
                text.Write('\n');
                foreach (var pair in part.Parts.Where(item => item.Part.RelationshipType != sharedStrings && (includeChildPart == null || includeChildPart(item.Part)))
                    .OrderBy(item => item.Id, StringComparer.Ordinal))
                    text.Write(pair.Id + "|" + pair.Part.RelationshipType + "|" + pair.Part.Name + "\n");
                foreach (var relationship in part.FingerprintReferenceRelationships())
                    text.Write(relationship.Id + "|" + relationship.Type + "|" + relationship.Target + "\n");
                text.Flush();
            }
            if (includeContent) {
                OfficeXmlNode root = writeContent == null ? ReadRoot(part) : default;
                if (writeContent != null || root.Exists) {
                    using var writer = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false, OmitXmlDeclaration = true });
                    if (writeContent != null) writeContent(writer); else ExcelPartRef.WriteMarkup(root, writer);
                    writer.Flush();
                } else {
                    using var input = part.OpenRead();
                    input.CopyTo(stream);
                }
            }
            stream.FlushFinalBlock();
        }
        return Convert.ToBase64String(hash.Hash!);
    }

    // Excel accepts VML drawings that are not well-formed XML; those are compared by their stored bytes.
    private static OfficeXmlNode ReadRoot(ExcelPartRef part) {
        try {
            return part.Root;
        } catch (XmlException) when (part.Kind == ExcelPartKind.VmlDrawing) {
            return default;
        }
    }
}
