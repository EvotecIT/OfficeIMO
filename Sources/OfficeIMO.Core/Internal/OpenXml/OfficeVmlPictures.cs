using System.Globalization;
using System.Xml;

namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>A picture in a VML drawing part, such as the one Office shows for an embedded object.</summary>
internal sealed class OfficeVmlPicture {
    internal OfficeVmlPicture(string relationshipId, OfficeImageSourceCrop crop) {
        RelationshipId = relationshipId;
        Crop = crop;
    }

    internal string RelationshipId { get; }
    internal OfficeImageSourceCrop Crop { get; }
    /// <summary>The cells an Excel shape covers: left column, offset, top row, offset, right column, offset, bottom row, offset.</summary>
    internal int[]? CellAnchor { get; private set; }

    internal void SetCellAnchor(string text) {
        string[] parts = text.Split(',');
        var values = new int[8];
        if (parts.Length != values.Length) return;
        for (int i = 0; i < values.Length; i++)
            if (!int.TryParse(parts[i].Trim(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out values[i]) || values[i] < 0) return;
        CellAnchor = values;
    }
}

/// <summary>Reads the pictures of a VML drawing part by the identifier of their shape.</summary>
internal static class OfficeVmlPictures {
    internal const int MaximumPartBytes = 16 * 1024 * 1024;
    private const string Vml = "urn:schemas-microsoft-com:vml";
    private const string Office = "urn:schemas-microsoft-com:office:office";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>Damaged markup gives the pictures in front of the damage.</summary>
    internal static Dictionary<string, OfficeVmlPicture> Read(byte[] part) {
        var pictures = new Dictionary<string, OfficeVmlPicture>(StringComparer.Ordinal);
        string? shape = null;
        OfficeVmlPicture? picture = null;
        int shapeDepth = 0;
        try {
            using var source = new MemoryStream(part, writable: false);
            using XmlReader reader = XmlReader.Create(source, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = MaximumPartBytes
            });
            while (reader.Read()) {
                // What follows a shape, such as an oval with an anchor of its own, does not belong to it.
                if (shape != null && reader.Depth <= shapeDepth) { shape = null; picture = null; }
                if (reader.NodeType != XmlNodeType.Element) continue;
                if (reader.NamespaceURI == Vml && reader.LocalName is "shape" or "rect") {
                    // A renamed shape keeps its number in o:spid.
                    shape = reader.GetAttribute("spid", Office) ?? reader.GetAttribute("id");
                    shapeDepth = reader.Depth;
                    picture = null;
                } else if (reader.NamespaceURI == Vml && reader.LocalName == "imagedata" && !string.IsNullOrEmpty(shape)) {
                    string? id = reader.GetAttribute("relid", Office) ?? reader.GetAttribute("id", Relationships);
                    if (string.IsNullOrEmpty(id) || pictures.ContainsKey(shape!)) continue;
                    pictures.Add(shape!, picture = new OfficeVmlPicture(id!, OfficeImageSourceCrop.FromClampedFractions(
                        Crop(reader, "cropleft"), Crop(reader, "croptop"), Crop(reader, "cropright"), Crop(reader, "cropbottom"))));
                } else if (reader.LocalName == "Anchor" && picture != null) {
                    picture.SetCellAnchor(reader.ReadString());
                }
            }
        } catch (XmlException) {
        }
        return pictures;
    }

    // A fraction, or 65536ths of the picture with the suffix f. A negative crop adds space, which is not drawn.
    private static double Crop(XmlReader reader, string name) {
        string? text = reader.GetAttribute(name);
        if (string.IsNullOrEmpty(text)) return 0D;
        bool fixedPoint = text!.EndsWith("f", StringComparison.OrdinalIgnoreCase);
        return OfficeRoundTripText.TryParse(fixedPoint ? text.Substring(0, text.Length - 1) : text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)
            ? fixedPoint ? value / 65536D : value : 0D;
    }
}
