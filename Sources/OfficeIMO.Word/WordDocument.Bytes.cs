using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Encodes this document using the selected physical format and output encryption.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    /// <exception cref="OfficeConversionException">The Word file type can't carry content the document holds and <see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>, or, under either policy, the document has a setting a DOC file can't express; the exception's report lists every such item, and the destination is not changed.</exception>
    public byte[] ToBytes(WordSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        options = WordSaveOptions.CreateEffective(options);
        WordFileFormat format = options.Format;
        string? password = ResolveSavePassword(options);
        if (password != null && format != WordFileFormat.Docx)
            throw new NotSupportedException("Password-protected DOC output is not supported.");
        byte[] bytes = ToWordBytes(format, options);
        if (password != null) bytes = OfficeEncryption.EncryptPackage(bytes, password);
        OfficeBoundedDocumentSave.EnsureWithinLimit(bytes.Length, options);
        cancellationToken.ThrowIfCancellationRequested();
        signatures.Complete();
        return bytes;
    }
}
