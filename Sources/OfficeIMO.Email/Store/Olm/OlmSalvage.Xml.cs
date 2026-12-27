using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

// Keeps the complete records of an XML entry that breaks off or is not well formed.
internal sealed partial class OlmSalvage {
    /// <summary>Counts an XML entry's top-level records, or returns -1 when the entry is not well-formed XML.</summary>
    private int CountXmlItems(ZipEntry entry, long dataOffset) {
        try {
            using Stream input = OpenPayload(entry, dataOffset);
            using XmlReader reader = OpenXml(input);
            if (reader.MoveToContent() != XmlNodeType.Element) return 0;
            string rootName = reader.LocalName;
            int count = 0;
            bool empty = reader.IsEmptyElement;
            reader.Read();
            while (!empty && !reader.EOF && reader.NodeType != XmlNodeType.EndElement) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (reader.NodeType == XmlNodeType.Element) {
                    if (OlmRecordReader.IsRecord(rootName, reader.LocalName) && ++count == int.MaxValue) return count;
                    reader.Skip();
                } else {
                    reader.Read();
                }
            }
            // Read to the end of the document so malformed trailing content is not admitted as a valid entry.
            while (reader.Read()) _cancellationToken.ThrowIfCancellationRequested();
            return count;
        } catch (Exception exception) when (exception is XmlException || exception is InvalidDataException ||
                                             exception is OfficeLimitExceededException) {
            return -1;
        }
    }

    private const string RecoveryXmlName = "OLM recovery XML";

    /// <summary>Opens an entry with the OLM reader's bounds, so recovery admits and materializes no more than a normal read.</summary>
    private OfficeXmlLimitingReader OpenXml(Stream input) =>
        OlmXmlTextReader.Open(input, RecoveryXmlName, _limits, () => _cancellationToken, out _);

    /// <summary>
    /// Whether reading stopped at a configured XML bound rather than at damage. A UTF-8 document has at least as
    /// many bytes as characters, so an XML error after more bytes than the character bound is that bound.
    /// </summary>
    private bool IsXmlLimit(Exception exception, long bytesRead) =>
        exception is OfficeLimitExceededException ||
        (exception is XmlException && bytesRead > _limits.MaxXmlCharactersPerItem);

    private bool TryRepairXml(ZipEntry entry, long dataOffset, int maxItems, long maxRead, out FileStream? repaired,
        out int items, out long consumed, out string? stopReason, out bool limited) {
        repaired = null;
        items = 0;
        consumed = 0;
        stopReason = null;
        limited = false;
        FileStream spill = _output.CreateSpill(".xml", deleteOnClose: true);
        bool transferred = false;
        try {
            transferred = RepairXml(entry, dataOffset, maxItems, maxRead, spill, ref items, ref consumed, ref stopReason,
                ref limited);
            if (transferred) repaired = spill;
            return transferred;
        } finally {
            if (!transferred) spill.Dispose();
        }
    }

    /// <summary>Copies up to <paramref name="maxItems"/> complete top-level records of an XML entry into a spill.</summary>
    private bool RepairXml(ZipEntry entry, long dataOffset, int maxItems, long maxRead, FileStream spill, ref int items,
        ref long consumed, ref string? stopReason, ref bool limited) {
        bool archiveBound = maxRead < _limits.MaxArchiveEntryBytes;
        var counting = new CountingStream(OpenPayload(entry, dataOffset, tolerateTruncation: true),
            Math.Min(_limits.MaxArchiveEntryBytes, maxRead),
            archiveBound ? _decodedLimitName : nameof(EmailStoreReaderOptions.MaxArchiveEntryBytes));
        try {
            using (counting)
            using (OfficeXmlLimitingReader reader = OpenXml(counting))
            using (XmlWriter writer = XmlWriter.Create(spill, new XmlWriterSettings {
                       Encoding = new UTF8Encoding(false), CloseOutput = false, OmitXmlDeclaration = true })) {
                bool started = false;
                int ordinal = 0;
                var oversized = new List<int>();
                try {
                    if (reader.MoveToContent() != XmlNodeType.Element) return false;
                    string rootName = reader.LocalName;
                    writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                    started = true;
                    if (reader.HasAttributes) writer.WriteAttributes(reader, defattr: false);
                    // Gives a record the prefixes of the root while it is written.
                    var root = new XElement(XName.Get(reader.LocalName, reader.NamespaceURI));
                    while (reader.MoveToNextAttribute()) {
                        if (reader.Prefix == "xmlns" || reader.Name == "xmlns")
                            root.Add(new XAttribute(reader.Prefix.Length == 0 ? "xmlns" : XNamespace.Xmlns + reader.LocalName, reader.Value));
                    }
                    reader.MoveToElement();
                    if (!reader.IsEmptyElement) {
                        reader.Read();
                        while (!reader.EOF && reader.NodeType != XmlNodeType.EndElement) {
                            _cancellationToken.ThrowIfCancellationRequested();
                            if (reader.NodeType == XmlNodeType.Element) {
                                if (!OlmRecordReader.IsRecord(rootName, reader.LocalName)) {
                                    reader.Skip();
                                    continue;
                                }
                                // The record is read through a subtree reader, so it is kept as soon as its end tag
                                // is read; damage right after it no longer discards it.
                                XElement? node = null;
                                using (XmlReader record = reader.ReadSubtree()) {
                                    reader.BeginRecord(OlmRecordReader.MaximumNodes(_limits));
                                    try {
                                        record.MoveToContent();
                                        node = (XElement)XNode.ReadFrom(record);
                                    } catch (OfficeLimitExceededException) when (reader.IsRecordTooLarge) {
                                        oversized.Add(ordinal);
                                    }
                                    reader.BeginRecord(long.MaxValue);
                                }
                                ordinal++;
                                if (node != null) {
                                    root.Add(node);
                                    RemoveInheritedDeclarations(node);
                                    node.WriteTo(writer);
                                    node.Remove();
                                }
                                if (node != null && ++items >= maxItems) {
                                    try {
                                        reader.Read();
                                        limited = reader.MoveToContent() == XmlNodeType.Element;
                                    } catch (Exception exception) when (exception is XmlException ||
                                                                         exception is InvalidDataException ||
                                                                         exception is IOException) {
                                        // What follows the last kept record is unknown, so the bound counts as reached.
                                        limited = true;
                                    }
                                    break;
                                }
                                reader.Read();
                            } else {
                                reader.Read();
                            }
                        }
                    }
                } catch (Exception exception) when (exception is XmlException || exception is InvalidDataException ||
                                                     exception is IOException) {
                    stopReason = exception.Message;
                    if (IsXmlLimit(exception, counting.BytesRead) || counting.ReachedLimit) _stoppedAtLimit = true;
                }
                if (started) writer.WriteEndElement();
                // Without any kept record the whole entry is reported as damaged.
                if (oversized.Count > 0 && items > 0 && OlmStoreReader.TryNormalizeArchivePath(entry.Name, out string normalized))
                    _omittedRecords[normalized] = oversized;
            }
        } catch (Exception exception) when (exception is XmlException || exception is InvalidDataException || exception is IOException) {
            stopReason = exception.Message;
            return false;
        } finally {
            // Bytes read count against the budget whether or not repair keeps any record.
            consumed = counting.BytesRead;
            if (counting.ReachedLimit) _stoppedAtLimit = true;
        }
        return items > 0;
    }

    /// <summary>
    /// Removes declarations that repeat the one of a parent. The subtree reader adds them where a prefix of the root is used,
    /// and each one would count as a field of the record. One that the record itself repeats goes too, so repair can keep a record that
    /// a normal read refuses for exactly these declarations. It has no more content than the limit allows.
    /// </summary>
    private static void RemoveInheritedDeclarations(XElement record) {
        foreach (XElement element in record.DescendantsAndSelf()) {
            foreach (XAttribute declaration in element.Attributes().Where(attribute => attribute.IsNamespaceDeclaration).ToList()) {
                XNamespace? inherited = declaration.Name.Namespace == XNamespace.None ? element.Parent!.GetDefaultNamespace()
                    : element.Parent!.GetNamespaceOfPrefix(declaration.Name.LocalName);
                if (inherited?.NamespaceName == declaration.Value) declaration.Remove();
            }
        }
    }
}
