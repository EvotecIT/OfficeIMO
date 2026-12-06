using System.IO.Compression;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;

namespace OfficeIMO.PowerPoint.LegacyPpt;

internal sealed partial class LegacyPptDocument {
    private static PowerPointSlideLayoutType? ReadCompositeLayoutType(LegacyPptRecord master) {
        const ushort compositeMasterId = 0x041d;
        const ushort contentMasterInfo = 0x041e;
        const int maxLayoutBytes = 256 * 1024;
        // A composite master combines the original main master with one round-trip layout.
        // Its slides may use a blank classic SlideAtom even when this layout is not blank.
        if (!master.Children.Any(child => child.Type == compositeMasterId && child.PayloadLength == 4)) return null;
        var layouts = master.Children.Where(child => child.Type == contentMasterInfo).Take(2).ToArray();
        if (layouts.Length != 1 || layouts[0].PayloadLength > maxLayoutBytes) return null;
        var record = layouts[0];
        byte[] bytes = record.CopyRecordBytes();
        var directory = OfficeArchiveSafety.ScanZipCentralDirectory(bytes, 8, record.PayloadLength, 64);
        if (!directory.IsValid || directory.LimitExceeded) return null;
        try {
            using var stream = new MemoryStream(bytes, 8, record.PayloadLength, writable: false);
            using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
            var entry = archive.GetEntry("drs/slideLayouts/slideLayout1.xml");
            if (entry == null || !OfficeArchiveSafety.TryGetLength(entry, out long length)
                || length <= 0 || length > maxLayoutBytes
                || OfficeArchiveSafety.IsCompressionRatioExceeded(entry, length, 100D)) return null;
            using var xml = XmlReader.Create(entry.Open(), new XmlReaderSettings {
                CloseInput = true,
                DtdProcessing = DtdProcessing.Prohibit,
                MaxCharactersInDocument = maxLayoutBytes,
                XmlResolver = null
            });
            xml.MoveToContent();
            if (xml.LocalName != "sldLayout" || xml.NamespaceURI != "http://schemas.openxmlformats.org/presentationml/2006/main")
                return null;
            return PowerPointSlideLayoutTypeTokens.TryParse(xml.GetAttribute("type"), out PowerPointSlideLayoutType type) ? type : null;
        } catch (Exception exception) when (exception is InvalidDataException or IOException or XmlException or NotSupportedException) {
            return null;
        }
    }
}
