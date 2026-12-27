using System.Runtime.CompilerServices;
using OfficeIMO.Drawing;

namespace OfficeIMO.IWork.Internal;

internal static class IWorkDrawingReader {
    private const uint PackageMetadataArchive = 11006;
    private const uint ImageArchive = 3005;
    private const uint StandinCaptionArchive = 3097;
    private static readonly ConditionalWeakTable<IWorkDocument, ImageLookup> ImageLookups = new();

    internal static IWorkGeometry? ReadGeometry(IWorkWireMessage drawable) {
        return ReadGeometry(drawable, out _);
    }

    internal static string? ReadOptionalString(IWorkWireMessage? message, int field,
        IWorkProjectionBudget projectionBudget, ref bool complete) {
        if (message == null) return null;
        string? value = message.GetString(field, out bool fieldComplete);
        if (!fieldComplete) complete = false;
        if (value != null) projectionBudget.AddTextCharacters(value.Length);
        return value;
    }

    internal static IWorkGeometry? ReadGeometry(IWorkWireMessage drawable, out bool complete,
        bool requirePositiveSize = false) {
        IWorkWireMessage? geometry = IWorkObjectIndex.TryGetMessage(drawable, 1, out bool malformedGeometry);
        complete = !malformedGeometry
            && !drawable.HasUnexpectedWireKind(1, IWorkWireKind.Bytes)
            && (!drawable.HasField(1) || geometry != null);
        if (geometry == null) {
            if (requirePositiveSize) complete = false;
            return null;
        }
        IWorkGeometry? result = ReadGeometryArchive(geometry, out bool archiveComplete,
            requirePositiveSize);
        if (!archiveComplete || result == null) complete = false;
        return result;
    }

    internal static bool HasPositiveSize(IWorkGeometry? geometry) => geometry != null
        && geometry.WidthPoints > 0 && geometry.HeightPoints > 0;

    internal static IWorkGeometry? ReadGeometryArchive(IWorkWireMessage geometry) {
        return ReadGeometryArchive(geometry, out _);
    }

    internal static IWorkGeometry? ReadGeometryArchive(IWorkWireMessage geometry, out bool complete,
        bool requirePositiveSize = false) {
        IWorkWireMessage? position = IWorkObjectIndex.TryGetMessage(geometry, 1, out bool malformedPosition);
        IWorkWireMessage? size = IWorkObjectIndex.TryGetMessage(geometry, 2, out bool malformedSize);
        complete = !malformedPosition && !malformedSize
            && !geometry.HasUnexpectedWireKind(1, IWorkWireKind.Bytes)
            && !geometry.HasUnexpectedWireKind(2, IWorkWireKind.Bytes)
            && (!geometry.HasField(1) || position != null)
            && (!geometry.HasField(2) || size != null);
        if (!complete) return null;
        double left = position?.GetFloat(1) ?? 0;
        double top = position?.GetFloat(2) ?? 0;
        double width = size?.GetFloat(1) ?? 0;
        double height = size?.GetFloat(2) ?? 0;
        // Native iWork angles increase counterclockwise. The shared geometry
        // contract and DrawingML use clockwise degrees.
        double rotation = -(geometry.GetFloat(4) ?? 0);
        if (position != null && (InvalidFloat(position, 1) || InvalidFloat(position, 2))
            || size != null && (InvalidFloat(size, 1) || InvalidFloat(size, 2))
            || InvalidFloat(geometry, 4)) {
            complete = false;
            return null;
        }
        if (!IsFinite(left) || !IsFinite(top) || !IsFinite(width) || !IsFinite(height)
            || !IsFinite(rotation) || width < 0 || height < 0
            || requirePositiveSize && (size == null
                || size.FieldCount(1) != 1 || size.FieldCount(2) != 1
                || width <= 0 || height <= 0)) {
            complete = false;
            return null;
        }
        return new IWorkGeometry(left, top, width, height, rotation);
    }

    internal static IWorkWireMessage? DrawableMessage(IWorkObjectIndex index, IWorkArchiveRecord record) {
        return DrawableMessage(index, record, out _);
    }

    internal static IWorkWireMessage? DrawableMessage(IWorkObjectIndex index, IWorkArchiveRecord record,
        out bool complete) {
        complete = true;
        IWorkWireMessage message;
        try {
            message = index.Message(record);
        } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
            complete = false;
            return null;
        }
        int depth = record.MessageType switch { ImageArchive or 6000 => 1, 2011 => 2, 7 => 3, _ => 0 };
        return depth == 0 ? null : Unwrap(message, depth, out complete);
    }

    internal static IWorkWireMessage? ShapeMessage(IWorkObjectIndex index, IWorkArchiveRecord record,
        out bool complete) {
        complete = true;
        if (record.MessageType is not 2011 and not 7) return null;
        try {
            return Unwrap(index.Message(record), record.MessageType == 7 ? 2 : 1, out complete);
        } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
            complete = false;
            return null;
        }
    }

    private static IWorkWireMessage? Unwrap(IWorkWireMessage message, int depth, out bool complete) {
        complete = true;
        IWorkWireMessage? current = message;
        for (int level = 0; level < depth && current != null; level++) {
            IWorkWireMessage? nested = IWorkObjectIndex.TryGetMessage(current, 1, out bool malformed);
            if (malformed || current.HasField(1) && nested == null) {
                complete = false;
                return null;
            }
            current = nested;
        }
        return current;
    }

    internal static IWorkImageAsset? ReadImage(IWorkDocument source,
        IWorkArchiveRecord record, IWorkProjectionBudget projectionBudget, out bool complete,
        bool requirePlainLayoutImage = false) {
        complete = true;
        if (record.MessageType != ImageArchive) return null;
        IWorkWireMessage message;
        try {
            message = source.Index.Message(record);
        } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
            complete = false;
            return null;
        }
        IWorkWireMessage? drawable = IWorkObjectIndex.TryGetMessage(message, 1, out bool malformedDrawable);
        if (malformedDrawable || message.HasUnexpectedWireKind(1, IWorkWireKind.Bytes)
            || drawable == null) {
            complete = false;
            return null;
        }
        var dataIdentifiers = new List<ulong>(6);
        var seenIdentifiers = new HashSet<ulong>();
        foreach (int field in new[] { 11, 15, 17, 13, 12, 23 }) {
            ulong? candidate = DataIdentifier(message, field, out bool identifierComplete);
            if (!identifierComplete) {
                complete = false;
                return null;
            }
            if (candidate.HasValue && seenIdentifiers.Add(candidate.Value)) {
                dataIdentifiers.Add(candidate.Value);
            }
        }
        if (dataIdentifiers.Count == 0) {
            complete = false;
            return null;
        }
        ImageLookup lookup = ImageLookups.GetValue(source, CreateImageLookup);
        if (!lookup.IsMetadataComplete) {
            complete = false;
            return null;
        }
        (DataEntry Data, IWorkPackageEntry Entry, string MediaType,
            int PixelWidth, int PixelHeight)? resolved = null;
        foreach (ulong dataIdentifier in dataIdentifiers) {
            if (lookup.DuplicateDataIdentifiers.Contains(dataIdentifier)
                || !lookup.DataEntries.TryGetValue(dataIdentifier, out DataEntry? candidateData)) continue;
            string candidatePath = "Data/" + candidateData.StoredFileName;
            if (!lookup.PackageEntries.TryGetValue(candidatePath,
                    out IWorkPackageEntry? candidateEntry)
                || lookup.UnreadableImages.ContainsKey(candidatePath)) continue;
            string candidateMediaType = MediaType(candidateEntry.Path, candidateEntry.Bytes);
            if (!IsEditableOwnerImageMediaType(candidateMediaType)) continue;
            (int? candidateWidth, int? candidateHeight) = IWorkImageInfo.Read(
                candidateEntry.Bytes, candidateMediaType,
                projectionBudget.RemainingDecodedImageBytes, out long candidateDecodedBytes,
                source.CancellationToken);
            projectionBudget.AddDecodedImageBytes(candidateDecodedBytes);
            if (!candidateWidth.HasValue || !candidateHeight.HasValue) {
                // Nothing was charged for it, so the next object that names it must not check it again.
                if (candidateDecodedBytes == 0) lookup.UnreadableImages.TryAdd(candidatePath, true);
                continue;
            }
            resolved = (candidateData, candidateEntry, candidateMediaType,
                candidateWidth.Value, candidateHeight.Value);
            break;
        }
        if (!resolved.HasValue) {
            complete = false;
            return null;
        }
        (DataEntry data, IWorkPackageEntry entry, string mediaType,
            int pixelWidth, int pixelHeight) = resolved.Value;
        bool requireGeometry = source.Kind == IWorkDocumentKind.Keynote;
        IWorkGeometry? geometry = ReadGeometry(drawable, out bool geometryComplete,
            requirePositiveSize: requireGeometry);
        if (!geometryComplete) complete = false;
        bool hasMask = message.HasBytes(5);
        OfficeImageSourceCrop sourceCrop = default;
        if (requirePlainLayoutImage && (geometry == null || message.HasField(5)
            || data.Identifier != DataIdentifier(message, 11, out _)
            || !IWorkKeynoteImageCropReader.IsUntransformed(drawable, geometry)
            || !IWorkKeynoteImageCropReader.IsPlainRaster(source.Index, message, drawable, pixelWidth, pixelHeight))) {
            complete = false;
        }
        if (message.HasField(5)) {
            if (source.Kind == IWorkDocumentKind.Keynote && complete && geometry != null
                && data.Identifier == DataIdentifier(message, 11, out _)
                && IWorkKeynoteImageCropReader.TryRead(source.Index, record, message, drawable, geometry,
                    pixelWidth, pixelHeight, out IWorkGeometry? visibleFrame, out sourceCrop)) {
                geometry = visibleFrame;
            } else {
                complete = false;
            }
        }
        string? hyperlink = drawable.GetString(4, out bool hyperlinkComplete);
        string? altText = drawable.GetString(8, out bool accessibilityComplete);
        if (!hyperlinkComplete || !accessibilityComplete) complete = false;
        projectionBudget.AddTextCharacters(data.PreferredFileName.Length);
        if (hyperlink != null) projectionBudget.AddTextCharacters(hyperlink.Length);
        if (altText != null) {
            projectionBudget.AddTextCharacters(altText.Length);
        }
        return new IWorkImageAsset(data.PreferredFileName, entry.Path, mediaType, entry.Bytes,
            pixelWidth, pixelHeight, geometry, hasMask,
            hyperlink, altText, new IWorkObjectIdentity(record), sourceCrop);
    }

    internal static bool IsEditableOwnerImageMediaType(string mediaType) =>
        mediaType is "image/png" or "image/jpeg";

    internal static bool HasPlainDrawableMetadata(IWorkObjectIndex index, IWorkWireMessage drawable) =>
        !drawable.HasField(9) // pencil annotations
        && HasEmptyCaption(index, drawable, 10, 12) && HasEmptyCaption(index, drawable, 11, 13);

    private static bool HasEmptyCaption(IWorkObjectIndex index, IWorkWireMessage drawable,
        int referenceField, int visibilityField) =>
        IWorkStrokeReader.ValidScalar(drawable, visibilityField, IWorkWireKind.Varint)
        && drawable.GetUnsigned(visibilityField).GetValueOrDefault() == 0
        && (!drawable.HasField(referenceField)
            || index.Dereference(drawable, referenceField) is { MessageType: StandinCaptionArchive, Length: 0 });

    private static ImageLookup CreateImageLookup(IWorkDocument source) {
        var entries = new Dictionary<string, IWorkPackageEntry>(StringComparer.Ordinal);
        foreach (IWorkPackageEntry entry in source.Entries) {
            if (!entries.ContainsKey(entry.Path)) entries.Add(entry.Path, entry);
        }
        IReadOnlyDictionary<ulong, DataEntry> dataEntries = ReadDataEntries(source,
            out ISet<ulong> duplicateIdentifiers, out bool metadataComplete);
        return new ImageLookup(dataEntries, entries, duplicateIdentifiers, metadataComplete);
    }

    private static IReadOnlyDictionary<ulong, DataEntry> ReadDataEntries(IWorkDocument source,
        out ISet<ulong> duplicateIdentifiers, out bool metadataComplete) {
        IWorkArchiveRecord? metadata = source.Index.UniqueOfType(PackageMetadataArchive,
            out bool duplicateMetadata);
        var duplicates = new HashSet<ulong>();
        duplicateIdentifiers = duplicates;
        metadataComplete = metadata != null && !duplicateMetadata;
        if (metadata == null) return new Dictionary<ulong, DataEntry>();
        int metadataEntryCount;
        try {
            metadataEntryCount = IWorkProtobuf.CountFields(metadata.Payload, 4,
                source.Options.MaxProtobufFieldCount);
        } catch (InvalidDataException exception)
            when (!IWorkProtobuf.IsLimitException(exception)) {
            metadataComplete = false;
            return new Dictionary<ulong, DataEntry>();
        }
        if (metadataEntryCount > source.Options.MaxImageMetadataEntries) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, "MaxImageMetadataEntries", source.Options.MaxImageMetadataEntries,
                message: $"iWork image metadata exceeds the configured catalog limit of {source.Options.MaxImageMetadataEntries} entries.");
        }
        var result = new Dictionary<ulong, DataEntry>();
        IReadOnlyList<IWorkWireMessage> messages = IWorkProtobuf.ParseRepeatedMessages(
            metadata.Payload, 4, source.Options.MaxImageMetadataEntries,
            nameof(IWorkLoadOptions.MaxImageMetadataEntries), source.Options, out bool malformedEntries);
        metadataComplete = !malformedEntries;
        foreach (IWorkWireMessage message in messages) {
            ulong? identifier = message.GetUnsigned(1);
            string? preferred = message.GetString(3, out bool preferredComplete);
            string? stored = message.GetString(4, out bool storedComplete) ?? preferred;
            if (message.FieldCount(1) != 1
                || message.HasUnexpectedWireKind(1, IWorkWireKind.Varint)
                || !preferredComplete || !storedComplete) metadataComplete = false;
            if (identifier.HasValue && preferred != null && stored != null
                && IsSafeFileName(stored)) {
                if (!result.ContainsKey(identifier.Value)) {
                    result.Add(identifier.Value, new DataEntry(identifier.Value, preferred, stored));
                } else {
                    duplicates.Add(identifier.Value);
                }
            }
        }
        return result;
    }

    private static ulong? DataIdentifier(IWorkWireMessage image, int field, out bool complete) {
        complete = true;
        if (!image.HasField(field)) return null;
        IWorkWireMessage? identifier = IWorkObjectIndex.TryGetMessage(
            image, field, out bool malformedIdentifier);
        ulong? value = identifier?.GetUnsigned(1);
        if (malformedIdentifier || identifier == null
            || identifier.FieldCount(1) != 1
            || identifier.HasUnexpectedWireKind(1, IWorkWireKind.Varint)
            || !value.HasValue) {
            complete = false;
            return null;
        }
        return value;
    }

    private static bool IsSafeFileName(string value) => value.Length > 0
        && value != "." && value != ".."
        && value.IndexOf('/') < 0 && value.IndexOf('\\') < 0;

    internal static string MediaType(string path, byte[] bytes) {
        string extension = Path.GetExtension(path).ToLowerInvariant();
        if (extension == ".png") return "image/png";
        if (extension is ".jpg" or ".jpeg") return "image/jpeg";
        if (extension == ".svg") return "image/svg+xml";
        if (extension == ".pdf") return "application/pdf";
        if (bytes.Length >= 8 && bytes[0] == 0x89 && bytes[1] == 0x50
            && bytes[2] == 0x4e && bytes[3] == 0x47) return "image/png";
        if (bytes.Length >= 3 && bytes[0] == 0xff && bytes[1] == 0xd8 && bytes[2] == 0xff) return "image/jpeg";
        return string.Empty;
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private static bool InvalidFloat(IWorkWireMessage message, int field) =>
        message.FieldCount(field) > 1
        || message.HasUnexpectedWireKind(field, IWorkWireKind.Fixed32)
        || message.HasField(field) && !message.GetFloat(field).HasValue;

    private sealed class DataEntry {
        internal DataEntry(ulong identifier, string preferredFileName, string storedFileName) {
            Identifier = identifier;
            PreferredFileName = preferredFileName;
            StoredFileName = storedFileName;
        }
        internal ulong Identifier { get; }
        internal string PreferredFileName { get; }
        internal string StoredFileName { get; }
    }

    private sealed class ImageLookup {
        internal ImageLookup(IReadOnlyDictionary<ulong, DataEntry> dataEntries,
            IReadOnlyDictionary<string, IWorkPackageEntry> packageEntries,
            ISet<ulong> duplicateDataIdentifiers, bool isMetadataComplete) {
            DataEntries = dataEntries;
            PackageEntries = packageEntries;
            DuplicateDataIdentifiers = duplicateDataIdentifiers;
            IsMetadataComplete = isMetadataComplete;
        }
        internal IReadOnlyDictionary<ulong, DataEntry> DataEntries { get; }
        internal IReadOnlyDictionary<string, IWorkPackageEntry> PackageEntries { get; }
        internal ISet<ulong> DuplicateDataIdentifiers { get; }
        internal bool IsMetadataComplete { get; }
        internal System.Collections.Concurrent.ConcurrentDictionary<string, bool> UnreadableImages { get; } = new(StringComparer.Ordinal);
    }
}
