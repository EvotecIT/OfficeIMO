namespace OfficeIMO.Core.Internal.OpenXml;

internal sealed partial class OfficeOpcEditablePackage {
    private Edit? _activeEdit;

    /// <summary>Captures the original storage of parts accessed for editing until the caller commits.</summary>
    internal Edit BeginEdit() {
        if (_activeEdit != null) throw new InvalidOperationException("The package already has an active edit.");
        return _activeEdit = new Edit(this);
    }

    private void CaptureForEdit(Part? part, string name) => _activeEdit?.Capture(part, name);

    internal sealed class Edit : IDisposable {
        private OfficeOpcEditablePackage? _package;
        private readonly Dictionary<string, Part?> _before = new(OfficeAsciiIgnoreCaseComparer.Instance);

        internal Edit(OfficeOpcEditablePackage package) => _package = package;

        internal void Commit() {
            if (_package == null) return;
            _package._activeEdit = null;
            _package = null;
#if NET8_0_OR_GREATER
            foreach (Part? part in _before.Values) part?.Compressed?.Content.Release();
#endif
            _before.Clear();
        }

        internal void Capture(Part? part, string name) {
            string identity = OfficeOpcPackage.GetPartIdentity(name);
            if (_before.ContainsKey(identity)) return;

            Part? original = null;
            if (part != null) {
                original = new Part(part.Name, part.Member) {
                    Deleted = part.Deleted,
                    DeletedContentType = part.DeletedContentType,
                    FromSource = part.FromSource,
                    Writer = part.Writer
                };

                if (part.Tree != null && (part.HasXmlEdits || !part.FromSource && part.Content == null)) {
                    // A previously edited XML part no longer matches its source ZIP entry.
                    // The rollback copy is usually a small part, so its writer flushes through a small buffer.
                    using var output = new MemoryStream();
                    _package!.WritePart(part, output, new OfficeXmlUtf8Writer(4 * 1024));
                    original.Content = output.ToArray();
                    original.ContentLength = original.Content.Length;
                    original.FromSource = false;
                } else if (part.Content is { } bytes) {
                    if (part.ContentPooled) {
                        original.Content = new byte[part.ContentLength];
                        Buffer.BlockCopy(bytes, 0, original.Content, 0, part.ContentLength);
                    } else {
                        original.Content = bytes;
                    }
                    original.ContentLength = part.ContentLength;
                    original.AssembledFromPieces = part.AssembledFromPieces;
                }
#if NET8_0_OR_GREATER
                // Only a replacement finds a part still compressed, so its content moves here instead of being copied.
                original.Compressed = part.Compressed;
                part.Compressed = null;
#endif
            }
            _before.Add(identity, original);
        }

        public void Dispose() {
            if (_package is not { } package) return;
            package._activeEdit = null;
            _package = null;

            foreach (KeyValuePair<string, Part?> entry in _before) {
                if (!package._byIdentity.TryGetValue(entry.Key, out Part? current)) continue;
                int index = package._parts.IndexOf(current);
                package.ReleaseStorage(current);
                if (entry.Value is { } previous) {
                    package._parts[index] = previous;
                    package._byIdentity[entry.Key] = previous;
                } else {
                    package._parts.RemoveAt(index);
                    package._byIdentity.Remove(entry.Key);
                }
            }

            package.PartDeletions++;
            package._contentTypes = null;
            package._overrides = null;
            package._relationshipIds.Clear();
            package._freePartNumbers.Clear();
            _before.Clear();
        }
    }
}
