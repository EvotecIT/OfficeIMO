using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private const int MaxSdtId = int.MaxValue - 1;

        private readonly HashSet<int> _usedSdtIds = new();
        private int _nextSdtId = 1;
        private readonly object _sdtIdLock = new();
        private bool _sdtIdsScanned;

        internal int GenerateSdtId() {
            lock (_sdtIdLock) {
                EnsureExistingSdtIdsScanned();
                if (_usedSdtIds.Count >= MaxSdtId) {
                    throw new InvalidOperationException("All available SDT identifiers are exhausted.");
                }

                var candidate = NormalizeCandidate(_nextSdtId);

                while (_usedSdtIds.Contains(candidate)) {
                    candidate = candidate >= MaxSdtId ? 1 : candidate + 1;
                }

                _usedSdtIds.Add(candidate);
                _nextSdtId = candidate >= MaxSdtId ? 1 : candidate + 1;
                return candidate;
            }
        }

        internal void AssignNewSdtIds(OfficeXmlNode root) {
            const int W = OfficeXmlNamespaces.WordprocessingML;
            foreach (OfficeXmlNode properties in WordFieldInventory.EnumerateFieldContent(root, reserveInactiveCompatibilityIds: true)) {
                if (!properties.Is(W, "sdtPr")) continue;
                OfficeXmlNode id = properties.Child(W, "id");
                if (id.Exists) id.SetAttribute(W, "val", OfficeXmlViewValues.Format(GenerateSdtId()));
            }
        }

        private void InitializeSdtIdState() {
            lock (_sdtIdLock) {
                _usedSdtIds.Clear();
                _nextSdtId = 1;
                _sdtIdsScanned = false;
            }
        }

        // Reading a document never needs new identifiers, so the existing ones are collected when the first one is generated.
        private void EnsureExistingSdtIdsScanned() {
            if (_sdtIdsScanned) return;
            foreach (var id in EnumerateExistingSdtIds()) {
                if (id <= 0) {
                    continue;
                }

                _usedSdtIds.Add(id);
                if (id >= _nextSdtId) {
                    _nextSdtId = id >= MaxSdtId ? 1 : id + 1;
                }
            }
            // Marked only after every part was read, so a scan that throws is retried on the next id.
            _sdtIdsScanned = true;
        }

        private IEnumerable<int> EnumerateExistingSdtIds() {
            const int W = OfficeXmlNamespaces.WordprocessingML;
            foreach (var story in WordFieldInventory.EnumerateStories(this, includeNotes: false)) {
                // Keep controls in every preserved branch distinct when another reader selects it.
                foreach (OfficeXmlNode properties in WordFieldInventory.EnumerateFieldContent(story.Root, reserveInactiveCompatibilityIds: true)) {
                    if (properties.Is(W, "sdtPr") &&
                        OfficeXmlViewValues.ParseInt32(properties.Child(W, "id").Attribute(W, "val")) is int id) yield return id;
                }
            }
        }

        private static int NormalizeCandidate(int candidate) {
            if (candidate <= 0 || candidate > MaxSdtId) {
                return 1;
            }

            return candidate;
        }

    }
}
