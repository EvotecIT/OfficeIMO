using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    internal sealed partial class WordDocumentMerge {
            private readonly Dictionary<int, int> _numberingMap = new();

        private void ImportNumbering(OfficeXmlNode source) {
            if (!source.WChild("abstractNum").Exists && !source.WChild("num").Exists) return;

            OfficeXmlNode destination = _destination.GetNumberingNode(create: true);
            var abstractMap = new Dictionary<int, int>();
            var usedNsids = new HashSet<string>(
                destination.WElements("abstractNum").Select(node => node.WChild("nsid").WVal()).OfType<string>(),
                StringComparer.OrdinalIgnoreCase);

            int nextAbstractId = checked(destination.WElements("abstractNum")
                .Select(node => node.WInt32("abstractNumId") ?? -1).DefaultIfEmpty(-1).Max() + 1);
            OfficeXmlNode cleanup = destination.WChild("numIdMacAtCleanup");
            OfficeXmlNode abstractAnchor = destination.WChild("num");
            if (abstractAnchor.IsNone) abstractAnchor = cleanup;
            if (abstractAnchor.IsNone) abstractAnchor = WordTableXml.TerminalExtension(destination);

            foreach (OfficeXmlNode definition in source.Children(W, "abstractNum")) {
                if (definition.WInt32("abstractNumId") is not int sourceId) continue;
                OfficeXmlNode clone = definition.Clone();
                clone.SetAttribute(W, "abstractNumId", nextAbstractId.ToString(CultureInfo.InvariantCulture));
                abstractMap[sourceId] = nextAbstractId++;

                OfficeXmlNode nsid = clone.WChild("nsid");
                if (nsid.WVal() is string existing && !usedNsids.Add(existing)) nsid.SetAttribute(W, "val", CreateUniqueNsid(usedNsids));

                foreach (OfficeXmlNode bullet in EnumerateImportedReferences(clone)
                    .Where(node => node.Is(W, "lvlPicBulletId")).ToArray()) bullet.Remove();

                RemapStyleReferences(clone);
                destination.InsertBefore(clone, abstractAnchor);
            }

            int nextNumberId = checked(destination.WElements("num")
                .Select(node => node.WInt32("numId") ?? 0).DefaultIfEmpty(0).Max() + 1);
            OfficeXmlNode numberAnchor = cleanup.Exists ? cleanup : WordTableXml.TerminalExtension(destination);
            foreach (OfficeXmlNode instance in source.Children(W, "num")) {
                if (instance.WInt32("numId") is not int sourceId) continue;
                OfficeXmlNode clone = instance.Clone();
                clone.SetAttribute(W, "numId", nextNumberId.ToString(CultureInfo.InvariantCulture));
                _numberingMap[sourceId] = nextNumberId++;

                OfficeXmlNode abstractId = clone.WChild("abstractNumId");
                if (abstractId.WInt32("val") is int original && abstractMap.TryGetValue(original, out int mapped)) {
                    abstractId.SetAttribute(W, "val", mapped.ToString(CultureInfo.InvariantCulture));
                }
                destination.InsertBefore(clone, numberAnchor);
            }
        }

        private void RemapNumberingReferences(OfficeXmlNode root) {
            if (_numberingMap.Count == 0) return;
            foreach (OfficeXmlNode node in EnumerateImportedReferences(root)) {
                if (node.Is(W, "numId") && node.WInt32("val") is int id && _numberingMap.TryGetValue(id, out int mapped)) {
                    node.SetAttribute(W, "val", mapped.ToString(CultureInfo.InvariantCulture));
                }
            }
        }

        private static string CreateUniqueNsid(HashSet<string> usedNsids) {
            uint next = usedNsids
                .Select(value => uint.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out uint parsed) ? parsed : 0U)
                .DefaultIfEmpty(0U)
                .Max();
            string candidate;
            do {
                next = next == uint.MaxValue ? 1U : next + 1U;
                candidate = next.ToString("X8", CultureInfo.InvariantCulture);
            } while (!usedNsids.Add(candidate));

            return candidate;
        }
    }
}
