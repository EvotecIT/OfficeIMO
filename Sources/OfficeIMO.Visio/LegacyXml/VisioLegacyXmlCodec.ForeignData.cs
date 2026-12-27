using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Visio;

internal static partial class VisioLegacyXmlCodec {
    private const string ImageRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
    private const string ObjectRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject";
    private static void ExtractForeignData(XElement content, VisioPackagePart owner, VisioXmlConversionReport report, ref int resourceCount, ref long totalBytes, CancellationToken cancellationToken) {
        int index = 1;
        foreach (XElement foreign in content.Descendants(Modern + "ForeignData")) {
            cancellationToken.ThrowIfCancellationRequested();
            if (++resourceCount > 1024) throw new InvalidDataException("Legacy foreign content exceeds 1024 resources.");
            if (foreign.Value.Length > 90_000_000) throw new InvalidDataException("Legacy foreign resource exceeds its encoded size limit.");
            byte[] bytes;
            try { bytes = OfficeBase64.FromBase64String(foreign.Value); }
            catch (FormatException exception) { throw new InvalidDataException("Legacy foreign data is not valid base64.", exception); }
            if (bytes.LongLength > 64L * 1024 * 1024 || (totalBytes += bytes.LongLength) > 128L * 1024 * 1024)
                throw new InvalidDataException("Legacy foreign content exceeds its decoded size limit.");
            bool claimedImage = (string?)foreign.Attribute("ForeignType") is "Bitmap" or "Metafile" or "EnhMetaFile";
            bool recognizedImage = OfficeImageReader.TryIdentifyByContent(VisioForeignImage.PrepareBitmap(bytes), null, out OfficeImageInfo info);
            bool image = claimedImage && recognizedImage;
            // Unknown bytes remain opaque embedded payloads even if the source labels them an image.
            if (!image) report.KeepsEmbeddedObjects = true;
            string contentType = image ? info.ContentType : "application/vnd.openxmlformats-officedocument.oleObject";
            string directory = image ? "media" : "embeddings";
            string name;
            do { name = "/visio/" + directory + "/legacy" + index++.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".bin"; }
            while (owner.Package.PartExists(name));
            VisioPackagePart part = owner.Package.CreatePart(name, contentType);
            using (Stream stream = part.OpenWrite()) stream.Write(bytes, 0, bytes.Length);
            string relationshipId = owner.CreateRelationship(image ? ImageRelationship : ObjectRelationship, OfficeOpcPartNames.GetRelativeTarget(owner.Name, name));
            foreign.ReplaceNodes(new XElement(Modern + "Rel", new XAttribute(Relationships + "id", relationshipId)));
            report.Add("VDX_FOREIGN_PRESERVED", "Embedded foreign bytes and metadata are preserved; image export reports unsupported payloads and placement separately.", OfficeConversionLossKind.Approximation,
                (string?)foreign.Parent?.Attribute("ID"));
        }
    }

    private static XElement InlineForeignData(VisioPackagePart owner, HashSet<string> handled, VisioXmlConversionReport report) {
        XElement content = Read(owner);
        foreach (XElement foreign in content.Descendants(Modern + "ForeignData").ToList()) {
            string? id = (string?)foreign.Element(Modern + "Rel")?.Attribute(Relationships + "id");
            if (id == null) { report.Add("VDX_FOREIGN_DATA", "Foreign content has no binary relationship."); foreign.Remove(); continue; }
            OfficeOpcRelationship rel = owner.GetRelationship(id);
            if (rel.IsExternal) { report.Add("VDX_FOREIGN_DATA", "External foreign content cannot be embedded in legacy XML."); foreign.Remove(); continue; }
            VisioPackagePart part = owner.Package.GetTargetPart(rel);
            if (rel.Type.EndsWith("/package", StringComparison.Ordinal))
                report.Add("VDX_FOREIGN_PACKAGE", "The bytes of an embedded Office document are kept, but legacy XML does not mark them as a document package.",
                    OfficeConversionLossKind.Approximation, (string?)foreign.Parent?.Attribute("ID"));
            using Stream input = part.OpenRead();
            using var output = new MemoryStream(); input.CopyTo(output);
            foreign.ReplaceNodes(Convert.ToBase64String(output.ToArray())); handled.Add(part.Name);
        }
        return content;
    }
}
