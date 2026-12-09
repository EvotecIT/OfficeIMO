using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>Which face of a family an embedded font holds.</summary>
    public enum PowerPointFontStyle {
        /// <summary>The regular face.</summary>
        Regular,
        /// <summary>The bold face.</summary>
        Bold,
        /// <summary>The italic face.</summary>
        Italic,
        /// <summary>The bold italic face.</summary>
        BoldItalic
    }

    /// <summary>One font face embedded in the presentation (File &gt; Options &gt; Save &gt; Embed fonts).</summary>
    public sealed class PowerPointEmbeddedFont {
        private readonly PowerPointPartRef _part;

        internal PowerPointEmbeddedFont(string typeface, PowerPointFontStyle style, PowerPointPartRef part) {
            Typeface = typeface;
            Style = style;
            _part = part;
        }

        /// <summary>The family name slides use to refer to the font.</summary>
        public string Typeface { get; }

        /// <summary>The face the part holds.</summary>
        public PowerPointFontStyle Style { get; }

        /// <summary>
        /// The TrueType or OpenType data, or null when PowerPoint stored the face compressed or obfuscated, which this
        /// library doesn't decode.
        /// </summary>
        public byte[]? GetFontData() => PowerPointFontData.ReadFont(_part.ReadBytes());

        /// <inheritdoc />
        public override string ToString() => Typeface + " (" + Style + ")";
    }

    public sealed partial class PowerPointDocument {
        private const string FontRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "font";
        private const string FontContentType = "application/x-fontdata";
        private static readonly string[] FontStyleElements = { "regular", "bold", "italic", "boldItalic" };

        /// <summary>The fonts embedded in the presentation, one entry per face.</summary>
        public IReadOnlyList<PowerPointEmbeddedFont> EmbeddedFonts {
            get {
                ThrowIfDisposed();
                PowerPointPartRef presentation = PresentationPartRef;
                var fonts = new List<PowerPointEmbeddedFont>();
                foreach (OfficeXmlNode font in presentation.Root.Child(OfficeXmlNamespaces.PresentationML, "embeddedFontLst")
                             .Children(OfficeXmlNamespaces.PresentationML, "embeddedFont")) {
                    string typeface = font.Child(OfficeXmlNamespaces.PresentationML, "font").Attribute("typeface") ?? string.Empty;
                    for (int index = 0; index < FontStyleElements.Length; index++) {
                        string? id = font.Child(OfficeXmlNamespaces.PresentationML, FontStyleElements[index]).Attribute(OfficeXmlNamespaces.Relationships, "id");
                        if (id != null && presentation.TryGetRelationship(id, out PowerPointRelationship relationship) && !relationship.TargetPart.IsNone) {
                            fonts.Add(new PowerPointEmbeddedFont(typeface, (PowerPointFontStyle)index, relationship.TargetPart));
                        }
                    }
                }
                return fonts;
            }
        }

        /// <summary>
        /// Embeds a TrueType or OpenType font face so the presentation shows it on computers without the font. The
        /// family and face come from the font itself; embedding the same face again replaces it.
        /// </summary>
        /// <exception cref="InvalidOperationException">The font's licence doesn't allow embedding.</exception>
        public PowerPointEmbeddedFont EmbedFont(byte[] fontData) {
            ArgumentNullException.ThrowIfNull(fontData);
            ThrowIfDisposed();
            OfficeOpcEditablePackage package = RequireEditablePackage();
            OfficeOpenTypeReader font = OfficeOpenTypeReader.TryCreate(fontData)
                ?? throw new ArgumentException("The data isn't a TrueType or OpenType font.", nameof(fontData));
            if (OfficeFontEmbeddingPermissions.TryRead(fontData) is { } permissions && permissions.OutlineEmbeddingRefusal is { } refusal) {
                throw new InvalidOperationException("The font can't be embedded: " + refusal);
            }
            string typeface = font.ReadFirstName(1) ?? font.ReadFamilyName()
                ?? throw new ArgumentException("The font has no family name.", nameof(fontData));
            (bool bold, bool italic) = font.ReadStyleLinking();
            var style = (PowerPointFontStyle)((bold ? 1 : 0) + (italic ? 2 : 0));

            // The face is wrapped first: a name it can't hold fails before the presentation changes.
            byte[] embedded = PowerPointFontData.WriteEmbeddedOpenType(font, fontData);
            PowerPointPartRef presentation = PresentationPartRef;
            OfficeXmlNode root = presentation.Root;
            OfficeXmlNode list = root.GetOrAddChild(OfficeXmlNamespaces.PresentationML, "embeddedFontLst", PPresentationView.Order);
            OfficeXmlNode entry = FindEmbeddedFont(list, typeface);
            if (entry.IsNone) {
                entry = list.Append(list.CreateElement(OfficeXmlNamespaces.PresentationML, "embeddedFont"));
                OfficeXmlNode description = entry.Append(entry.CreateElement(OfficeXmlNamespaces.PresentationML, "font"));
                description.SetAttribute("typeface", typeface);
            }
            RemoveEmbeddedFace(presentation, entry, style);

            string partName = NextPartName(package, FontContentType, "/ppt/fonts/font", ".fntdata");
            package.CreateBinaryPart(partName, FontContentType, embedded);
            string id = package.AddRelationship(presentation.Name, FontRelationshipType, OfficeOpcPartNames.GetRelativeTarget(presentation.Name, partName));
            OfficeXmlNode faceElement = entry.CreateElement(OfficeXmlNamespaces.PresentationML, FontStyleElements[(int)style]);
            faceElement.SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
            OfficeXmlNode before = default;
            for (int index = (int)style + 1; index < FontStyleElements.Length && before.IsNone; index++) {
                before = entry.Child(OfficeXmlNamespaces.PresentationML, FontStyleElements[index]);
            }
            entry.InsertBefore(faceElement, before);
            root.SetBooleanAttribute("embedTrueTypeFonts", true);
            presentation.MarkEdited();
            PackagePartAdded();
            return EmbeddedFonts.Last(embedded => string.Equals(embedded.Typeface, typeface, StringComparison.OrdinalIgnoreCase) && embedded.Style == style);
        }

        /// <summary>Removes every embedded face of a font family.</summary>
        /// <returns>Whether the presentation had the font embedded.</returns>
        public bool RemoveEmbeddedFont(string typeface) {
            ArgumentNullException.ThrowIfNull(typeface);
            ThrowIfDisposed();
            PowerPointPartRef presentation = PresentationPartRef;
            OfficeXmlNode list = presentation.Root.Child(OfficeXmlNamespaces.PresentationML, "embeddedFontLst");
            OfficeXmlNode entry = FindEmbeddedFont(list, typeface);
            if (entry.IsNone) return false;
            RequireEditablePackage();
            for (int index = 0; index < FontStyleElements.Length; index++) RemoveEmbeddedFace(presentation, entry, (PowerPointFontStyle)index);
            entry.Remove();
            if (list.FirstChild.IsNone) {
                list.Remove();
                presentation.Root.SetAttribute("embedTrueTypeFonts", null);
            }
            presentation.MarkEdited();
            return true;
        }

        private static OfficeXmlNode FindEmbeddedFont(OfficeXmlNode list, string typeface) {
            foreach (OfficeXmlNode font in list.Children(OfficeXmlNamespaces.PresentationML, "embeddedFont")) {
                if (string.Equals(font.Child(OfficeXmlNamespaces.PresentationML, "font").Attribute("typeface"), typeface, StringComparison.OrdinalIgnoreCase)) return font;
            }
            return default;
        }

        private static void RemoveEmbeddedFace(PowerPointPartRef presentation, OfficeXmlNode entry, PowerPointFontStyle style) {
            OfficeXmlNode existing = entry.Child(OfficeXmlNamespaces.PresentationML, FontStyleElements[(int)style]);
            if (existing.IsNone) return;
            string? id = existing.Attribute(OfficeXmlNamespaces.Relationships, "id");
            existing.Remove();
            // The font part goes too, unless something else still uses it.
            if (id != null) presentation.RemoveRelationshipIfUnused(id, default, deleteDetachedGraph: true);
        }
    }

    /// <summary>
    /// Embedded OpenType (EOT) wrapping for <c>.fntdata</c> parts: a header describing the face, then the font data.
    /// Faces are written uncompressed and unobfuscated; read back only when stored that way.
    /// </summary>
    internal static class PowerPointFontData {
        private const uint Version = 0x00020001;
        private const ushort MagicNumber = 0x504C;
        private const uint CompressedFlag = 0x4, ObfuscatedFlag = 0x10000000;

        internal static byte[] WriteEmbeddedOpenType(OfficeOpenTypeReader font, byte[] fontData) {
            byte[] os2 = new byte[86];
            if (font.TryGetTable("OS/2", out int os2Offset, out int os2Length)) Array.Copy(fontData, os2Offset, os2, 0, Math.Min(os2Length, os2.Length));
            uint checkSumAdjustment = font.TryGetTable("head", out int headOffset, out int headLength) && headLength >= 12 ? font.ReadUInt32(headOffset + 8) : 0U;
            using var output = new MemoryStream();
            using var writer = new BinaryWriter(output, Encoding.Unicode);
            writer.Write(0U); // EOT size, patched below.
            writer.Write((uint)fontData.Length);
            writer.Write(Version);
            writer.Write(0U); // Flags: no subsetting, compression or obfuscation.
            writer.Write(os2, 32, 10); // PANOSE.
            writer.Write((byte)1); // DEFAULT_CHARSET.
            writer.Write((byte)((BigEndian16(os2, 62) & 1) != 0 ? 1 : 0));
            writer.Write((uint)BigEndian16(os2, 4));
            writer.Write(BigEndian16(os2, 8));
            writer.Write(MagicNumber);
            for (int index = 0; index < 4; index++) writer.Write(BigEndian32(os2, 42 + index * 4));
            for (int index = 0; index < 2; index++) writer.Write(BigEndian32(os2, 78 + index * 4));
            writer.Write(checkSumAdjustment);
            for (int index = 0; index < 4; index++) writer.Write(0U);
            foreach (ushort nameId in new ushort[] { 1, 2, 5, 4 }) {
                writer.Write((ushort)0); // Padding.
                byte[] name = Encoding.Unicode.GetBytes(font.ReadFirstName(nameId) ?? string.Empty);
                if (name.Length > ushort.MaxValue) throw new ArgumentException("The font's name " + nameId + " is too long to embed.", "fontData");
                writer.Write((ushort)name.Length);
                writer.Write(name);
            }
            writer.Write((ushort)0); // Padding.
            writer.Write((ushort)0); // No root string.
            writer.Write(fontData);
            writer.Flush();
            byte[] result = output.ToArray();
            BitConverter.GetBytes((uint)result.Length).CopyTo(result, 0);
            return result;
        }

        internal static byte[]? ReadFont(byte[] part) {
            if (part.Length < 16) return null;
            uint eotSize = BitConverter.ToUInt32(part, 0), fontSize = BitConverter.ToUInt32(part, 4), flags = BitConverter.ToUInt32(part, 12);
            if (eotSize != part.Length || fontSize == 0 || fontSize > part.Length || (flags & (CompressedFlag | ObfuscatedFlag)) != 0) {
                return OfficeOpenTypeReader.TryCreate(part) != null ? part : null;
            }
            byte[] font = new byte[fontSize];
            Array.Copy(part, part.Length - (int)fontSize, font, 0, (int)fontSize);
            return OfficeOpenTypeReader.TryCreate(font) != null ? font : null;
        }

        private static ushort BigEndian16(byte[] data, int offset) => (ushort)((data[offset] << 8) | data[offset + 1]);

        private static uint BigEndian32(byte[] data, int offset) =>
            ((uint)data[offset] << 24) | ((uint)data[offset + 1] << 16) | ((uint)data[offset + 2] << 8) | data[offset + 3];
    }
}
