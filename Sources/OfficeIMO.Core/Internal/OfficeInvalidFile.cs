using System.Security.Cryptography;
using System.Xml;
using OfficeIMO.Drawing;

namespace OfficeIMO.Core.Internal;

/// <summary>
/// Turns the errors parsers use for damaged content into <see cref="OfficeInvalidFileException"/> where a document is loaded.
/// Parsers keep throwing <see cref="InvalidDataException"/> and <see cref="XmlException"/>, so shared parsing code does not need
/// to know which format it reads for.
/// </summary>
internal static class OfficeInvalidFile {
    /// <summary>Runs a load and reports damaged content as <paramref name="owner"/>'s.</summary>
    internal static T Read<T>(string owner, Func<T> read) {
        try {
            return read();
        } catch (Exception exception) when (IsContentFailure(exception)) {
            throw Translate(owner, exception);
        }
    }

    /// <summary>
    /// Runs a conversion of a loaded document. Parts and values that the load left alone are read here for the first time, and
    /// readers report a stored number or token that does not parse with <see cref="FormatException"/> or
    /// <see cref="OverflowException"/>, so those count as damaged content as well. An <see cref="InvalidDataException"/> stays as
    /// it is: converters throw it on purpose, for content they refuse, and callers catch it.
    /// </summary>
    internal static T Convert<T>(string owner, Func<T> convert) {
        try {
            return convert();
        } catch (Exception exception) when (IsConversionFailure(exception)) {
            throw Translate(owner, exception);
        }
    }

    /// <summary>Draws the images of a loaded document like <see cref="Convert{T}"/>. A failure in the caller's consumer stays as it is.</summary>
    internal static void ConvertImages(string owner, OfficeImageExportConsumer consumer, Action<OfficeImageExportConsumer> export) {
        Exception? consumerFailure = null;
        try {
            export(result => {
                try {
                    consumer(result);
                } catch (Exception exception) {
                    consumerFailure = exception;
                    throw;
                }
            });
        } catch (Exception exception) when (!ReferenceEquals(exception, consumerFailure) && IsConversionFailure(exception)) {
            throw Translate(owner, exception);
        }
    }

    private static bool IsConversionFailure(Exception exception) => exception is FormatException or OverflowException
        || exception is not InvalidDataException && IsContentFailure(exception);

    /// <summary>
    /// Runs a save of a loaded document in its own format. A part that the load left alone is parsed here for the first time,
    /// so XML that does not parse is damaged content of the loaded file. Other failures stay as they are.
    /// </summary>
    internal static T Save<T>(string owner, Func<T> save) {
        try {
            return save();
        } catch (XmlException exception) {
            throw Translate(owner, exception);
        }
    }

    /// <inheritdoc cref="Read{T}"/>
    internal static async Task<T> ReadAsync<T>(string owner, Func<Task<T>> read) {
        try {
            return await read().ConfigureAwait(false);
        } catch (Exception exception) when (IsContentFailure(exception)) {
            throw Translate(owner, exception);
        }
    }

    /// <summary>
    /// Reads content under a byte limit and reports only an exceeded limit as <paramref name="owner"/>'s, named after the
    /// <paramref name="limitName"/> the caller set, with <paramref name="message"/> when there is one. Other failures stay as they are.
    /// </summary>
    internal static T ReadLimited<T>(string owner, Func<T> read, string limitName = "MaxInputBytes", string? message = null) {
        try {
            return read();
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw ContentLimit(owner, limitName, exception, message);
        }
    }

    /// <inheritdoc cref="ReadLimited{T}"/>
    internal static async Task<T> ReadLimitedAsync<T>(string owner, Func<Task<T>> read, string limitName = "MaxInputBytes", string? message = null) {
        try {
            return await read().ConfigureAwait(false);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw ContentLimit(owner, limitName, exception, message);
        }
    }

    /// <summary>
    /// Whether the content caused the failure. A wrong password has its own exception, so a <see cref="CryptographicException"/>
    /// here is encrypted content that does not match its own checksum.
    /// </summary>
    internal static bool IsContentFailure(Exception exception) =>
        exception is InvalidDataException or XmlException or EndOfStreamException or CryptographicException
        // Text that is not valid in the encoding the format declares.
        || exception is System.Text.DecoderFallbackException
        // Shared package and archive code does not know the format it reads for, so the loader puts its own name on the failure.
        || exception is OfficeInvalidFileException { Owner: OfficeLimitOwners.Office or OfficeLimitOwners.Archives }
        || exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Office };

    /// <summary>Whether the XML reader stopped at its character limit. It names its own setting in the message, in every language.</summary>
    internal static bool IsXmlCharacterLimit(XmlException exception) =>
        exception.Message.IndexOf(nameof(XmlReaderSettings.MaxCharactersInDocument), StringComparison.Ordinal) >= 0;

    // Open XML formats limit each part through OfficeOpenXmlPackageOptions.MaxCharactersInPart; other formats through the reader setting.
    private static string XmlCharacterLimitName(string owner) => owner switch {
        OfficeLimitOwners.Office or OfficeLimitOwners.Word or OfficeLimitOwners.Excel or OfficeLimitOwners.PowerPoint
            => "MaxCharactersInPart",
        OfficeLimitOwners.Visio => "MaxPackageXmlCharacters",
        OfficeLimitOwners.Opml or OfficeLimitOwners.DocBook or OfficeLimitOwners.Project => "MaxXmlCharacters",
        _ => nameof(XmlReaderSettings.MaxCharactersInDocument)
    };

    /// <summary>Creates the exception for an Office package that is damaged or is not the expected kind of document.</summary>
    internal static OfficeInvalidFileException Package(string message, Exception? innerException = null, string? partName = null) =>
        new(OfficeLimitOwners.Office, message, innerException, item: partName);

    private static OfficeLimitExceededException ContentLimit(string owner, string limitName, InvalidDataException exception, string? message = null) =>
        new(owner, limitName, OfficeStreamReader.GetExceededSizeLimit(exception), message: message ?? exception.Message, innerException: exception);

    /// <summary>Creates the exception a load throws for <paramref name="exception"/>.</summary>
    internal static IOException Translate(string owner, Exception exception) {
        if (exception is OfficeLimitExceededException limit) return limit.WithOwner(owner);
        if (exception is OfficeInvalidFileException shared)
            return new OfficeInvalidFileException(owner, shared.Message, shared, shared.Code, shared.Offset, shared.Item);
        if (exception is InvalidDataException invalid && OfficeStreamReader.GetExceededSizeLimit(invalid) is not null)
            return ContentLimit(owner, "MaxInputBytes", invalid);
        if (exception is XmlException xml && IsXmlCharacterLimit(xml))
            return new OfficeLimitExceededException(owner, XmlCharacterLimitName(owner), null, message: xml.Message, innerException: xml);
        long? offset = exception.Data[OfficeCorruptData.OffsetKey] is long position ? position : null;
        return new OfficeInvalidFileException(owner, exception.Message, exception, offset: offset);
    }
}
