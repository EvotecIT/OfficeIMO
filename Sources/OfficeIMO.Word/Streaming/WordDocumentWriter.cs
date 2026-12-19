using System.Globalization;
using System.IO.Compression;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Writes a DOCX package in body order while retaining only bounded declarations and packaging metadata.</summary>
/// <remarks>Call <see cref="Complete"/> to publish the document. Disposing an incomplete file writer discards the staging file.
/// Instances are intended for one caller at a time.</remarks>
public sealed partial class WordDocumentWriter : IDisposable {
    private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string Xml = "http://www.w3.org/XML/1998/namespace";
    private const string MainPart = "word/document.xml";
    private readonly Stream _destination;
    private readonly bool _leaveOpen;
    private readonly string? _finalPath;
    private readonly string? _temporaryPath;
    private readonly OfficeFileCommit.ConflictPolicy _conflict;
    private readonly Stream _output;
    private readonly CompressionLevel _compression;
    private readonly int _maximumResources;
    private OfficeOpcStreamingArchive? _archive;
    private XmlWriter? _body;
    private bool _failed;
    private bool _completed;
    private bool _disposed;
    private int _busy;
    private readonly Action<OfficeConversionReport>? _onReport;
    private readonly OfficeSaveReport _saving = new("Word");

    internal WordDocumentWriter(Stream destination, WordWriterOptions options, bool leaveOpen,
        OfficeFileCommit.ConflictPolicy conflict, string? finalPath = null, string? temporaryPath = null) {
        _destination = destination;
        _output = new OfficeLimitedWriteStream(destination, options.MaxOutputBytes, leaveOpen: true);
        _leaveOpen = leaveOpen;
        _finalPath = finalPath;
        _temporaryPath = temporaryPath;
        _conflict = conflict;
        _compression = options.CompressionLevel;
        _maximumResources = options.MaxResources;
        _onReport = options.OnReport;
        _archive = new OfficeOpcStreamingArchive(_output);
        try {
            _body = _archive.OpenXml(MainPart, _compression);
            _body.WriteStartElement("w", "document", W);
            _body.WriteAttributeString("xmlns", "r", null, R);
            _body.WriteStartElement("w", "body", W);
        } catch {
            ClosePackage();
            throw;
        }
    }

    /// <summary>Completes the final section and publishes the package.</summary>
    /// <param name="section">Optional settings for the final section.</param>
    /// <param name="cancellationToken">Cancels writing or file publication.</param>
    public void Complete(WordWriterSectionOptions? section = null, CancellationToken cancellationToken = default) {
        EnterWrite(cancellationToken);
        try {
            WriteSectionProperties(section ?? new WordWriterSectionOptions());
            XmlWriter body = _body!;
            body.WriteEndElement();
            body.WriteEndElement();
            body.Dispose();
            _body = null;

            WriteResourceParts(cancellationToken);
            _archive!.Dispose();
            _archive = null;
            _destination.Flush();
            cancellationToken.ThrowIfCancellationRequested();
            if (_temporaryPath != null) {
                _destination.Dispose();
                OfficeFileCommit.CommitTemporaryFileAtomically(_temporaryPath, _finalPath!, _conflict);
            }
            _completed = true;
        } catch {
            _failed = true;
            throw;
        } finally {
            ExitWrite();
        }
        _onReport?.Invoke(_finalPath != null ? _saving.ToPath(_finalPath, 1) : _saving.ToStream("Docx", 1));
    }

    /// <summary>Closes the writer. An incomplete staged file is discarded.</summary>
    public void Dispose() {
        if (_disposed) return;
        if (Interlocked.CompareExchange(ref _busy, 1, 0) != 0)
            throw new InvalidOperationException("Complete the current write before disposing the writer.");
        _disposed = true;
        try {
            ClosePackage();
        } finally {
            try {
                if (!_leaveOpen) _destination.Dispose();
            } finally {
                if (!_completed && _temporaryPath != null) File.Delete(_temporaryPath);
                ExitWrite();
            }
        }
    }

    private void ClosePackage() {
        try {
            _body?.Dispose();
        } finally {
            _body = null;
            var archive = _archive;
            _archive = null;
            archive?.Dispose();
        }
    }

    private void EnterWrite(CancellationToken token) {
        if (Interlocked.CompareExchange(ref _busy, 1, 0) != 0)
            throw new InvalidOperationException("Complete the current write before starting another operation.");
        try {
            if (_disposed) throw new ObjectDisposedException(nameof(WordDocumentWriter));
            if (_completed || _failed) throw new InvalidOperationException("This writer can no longer accept content.");
            token.ThrowIfCancellationRequested();
        } catch {
            if (token.IsCancellationRequested) _failed = true;
            ExitWrite();
            throw;
        }
    }

    private void ExitWrite() => Volatile.Write(ref _busy, 0);

    private void ReserveResource() {
        if (_styles.Count + _lists.Count + _images.Count + _stories.Count >= _maximumResources)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Word, "MaxResources", _maximumResources, message: "The Word writer resource limit was reached.");
    }

    private static string Number(long value) => value.ToString(CultureInfo.InvariantCulture);
    private static void Start(XmlWriter xml, string name) => xml.WriteStartElement("w", name, W);
    private static void Attribute(XmlWriter xml, string name, string value) => xml.WriteAttributeString("w", name, W, value);
    private static void Val(XmlWriter xml, string name, string value) {
        Start(xml, name);
        Attribute(xml, "val", value);
        xml.WriteEndElement();
    }
}
