namespace OfficeIMO.Pdf {

    internal static partial class ResourceResolver {
        // A custom encoding stream can use an official-looking CMapName without the official semantics.
        // Only an actual predefined name and compatible descendant ROS select bundled Unicode mappings; an embedded
        // CMap contributes its own codespace and code-to-CID ranges, which the descendant's Adobe collection then
        // maps to Unicode. Without a bundled or matching collection the CMap still splits text into its codes and
        // selects the CIDs that an embedded program draws.
        private static Lazy<PdfPredefinedCMap>? ResolvePredefinedCMap(
            PdfDictionary font,
            Dictionary<int, PdfIndirectObject> objects) {
            if (font.Get<PdfName>("Subtype")?.Name != "Type0" ||
                !font.Items.TryGetValue("Encoding", out PdfObject? encodingObject) ||
                !font.Items.TryGetValue("DescendantFonts", out PdfObject? descendantsObject) ||
                ResolveArray(descendantsObject, objects) is not PdfArray { Items.Count: 1 } descendants ||
                ResolveDict(descendants.Items[0], objects) is not PdfDictionary descendant ||
                descendant.Get<PdfName>("Subtype")?.Name is not ("CIDFontType0" or "CIDFontType2")) return null;
            PdfDictionary? info = descendant.Items.TryGetValue("CIDSystemInfo", out PdfObject? infoObject) ? ResolveDict(infoObject, objects) : null;
            string ReadString(string key) => info != null && info.Items.TryGetValue(key, out PdfObject? value) &&
                ResolveObject(value, objects) is PdfStringObj text ? text.Value : string.Empty;
            string registry = ReadString("Registry");
            string ordering = ReadString("Ordering");
            PdfObject? encoding = ResolveObject(encodingObject, objects);
            if (encoding is PdfName name) {
                return PdfPredefinedCMap.Find(name.Name, registry, ordering) ?? PdfPredefinedCMap.FindWithoutUnicode(name.Name);
            }
            if (encoding is not PdfStream stream) return null;
            string? unicodeOrdering = PdfPredefinedCMap.HasUnicodeCollection(registry, ordering) ? ordering : null;
            return new Lazy<PdfPredefinedCMap>(() => {
                byte[]? data = Filters.StreamDecoder.Decode(stream, objects);
                return data == null ? PdfPredefinedCMap.Empty : PdfPredefinedCMap.FromEmbeddedCMap(data, unicodeOrdering);
            });
        }

        private static double SumPredefinedCidWidths(byte[] bytes, CidWidthMap? widths, Lazy<PdfPredefinedCMap> predefined, PdfFontResource font) {
            if (bytes == null || bytes.Length == 0) return 0D;
            PdfPredefinedCMap mapping = predefined.Value;
            // An embedded CMap this reader cannot use selects no CIDs. Measure as an unmapped composite font does,
            // not as CID 0 for every code, so text decoded through ToUnicode keeps its positions.
            if (ReferenceEquals(mapping, PdfPredefinedCMap.Empty)) {
                if (bytes.Length % 2 != 0) return 0D;
                return widths != null ? SumWidthsCid(bytes, widths) : bytes.Length / 2D * 1000D;
            }
            // A string that ends inside a code is a prefix probe; it has no advance yet.
            if (!mapping.HasCompleteCodes(bytes, 0, bytes.Length)) return 0D;
            double sum = 0D;
            for (int index = 0; index < bytes.Length;) {
                int length = mapping.GetCodeLength(bytes, index);
                if (!mapping.TryGetPaintedCid(bytes, index, length, out int cid)) throw new PdfUnsupportedTextMappingException(font);
                sum += widths?.GetWidth(cid) ?? 1000D;
                index += length;
            }
            return sum;
        }
    }
}
