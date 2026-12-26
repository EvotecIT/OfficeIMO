using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfEmbeddedFontFamily {
    private const int MaxSystemFaceCollections = 16;
    private const int MaxSelectedSystemFaces = 64;
    private static readonly System.Collections.Generic.Dictionary<string, System.Lazy<OfficeFontFaceCollection?>> SystemFaceCollections =
        new(System.StringComparer.Ordinal);
    private static readonly object SystemFaceCollectionsLock = new();
    private static readonly System.Collections.Generic.Dictionary<OfficeFontFace, PdfEmbeddedFontFamily> SelectedSystemFaces =
        new();
    private static readonly object SelectedSystemFacesLock = new();

    internal static bool TryResolveSystemFace(
        string familyName,
        OfficeFontFaceDescriptor descriptor,
        string text,
        out PdfEmbeddedFontFamily? selected) {
        selected = null;
        if (string.IsNullOrWhiteSpace(familyName) || string.IsNullOrEmpty(text)) return false;
        string normalizedFamily = NormalizeFamilyKey(familyName);
        if (normalizedFamily.Length == 0) return false;
        System.Lazy<OfficeFontFaceCollection?> collection;
        lock (SystemFaceCollectionsLock) {
            if (!SystemFaceCollections.TryGetValue(normalizedFamily, out collection!)) {
                collection = new System.Lazy<OfficeFontFaceCollection?>(
                    () => LoadSystemFaceCollection(familyName.Trim()),
                    System.Threading.LazyThreadSafetyMode.ExecutionAndPublication);
                if (SystemFaceCollections.Count < MaxSystemFaceCollections) {
                    SystemFaceCollections.Add(normalizedFamily, collection);
                }
            }
        }

        return collection.Value != null
            && TrySelectSystemFace(collection.Value, familyName, descriptor, text, out selected);
    }

    internal static bool TryResolveSystemFaceFromFiles(
        string familyName,
        System.Collections.Generic.IEnumerable<string> fontFiles,
        OfficeFontFaceDescriptor descriptor,
        string text,
        out PdfEmbeddedFontFamily? selected) {
        selected = null;
        if (string.IsNullOrWhiteSpace(familyName) || string.IsNullOrEmpty(text)) return false;
        OfficeFontFaceCollection? collection = LoadSystemFaceCollection(familyName, fontFiles);
        return collection != null
            && TrySelectSystemFace(collection, familyName, descriptor, text, out selected);
    }

    internal static bool TrySelectSystemFace(
        OfficeFontFaceCollection collection,
        string familyName,
        OfficeFontFaceDescriptor descriptor,
        string text,
        out PdfEmbeddedFontFamily? selected) {
        selected = null;
        if (!collection.TryResolveFaceForText(text, familyName, out OfficeFontFace? face, descriptor)) return false;
        if (face == null) return false;
        lock (SelectedSystemFacesLock) {
            if (SelectedSystemFaces.TryGetValue(face, out selected)) return true;
        }
        byte[] data = face.Bytes;
        string faceName = TryReadTrueTypeNameMetadata(data, out TrueTypeNameMetadata? metadata)
            ? metadata?.FullName ?? string.Empty
            : string.Empty;
        if (string.IsNullOrWhiteSpace(faceName)
            || string.Equals(faceName, familyName, System.StringComparison.OrdinalIgnoreCase)) {
            faceName = familyName + " Weight " + face.Descriptor.Weight.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + " " + face.Descriptor.Slant;
        }
#if NET6_0_OR_GREATER
        string programId = System.Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(data));
#else
        using var sha256 = System.Security.Cryptography.SHA256.Create();
        string programId = System.BitConverter.ToString(sha256.ComputeHash(data)).Replace("-", string.Empty);
#endif
        string boundedFaceName = faceName.Length <= 32 ? faceName : faceName.Substring(0, 32);
        selected = new PdfEmbeddedFontFamily("OfficeIMO-SystemFace-" + boundedFaceName + "-" + programId, data,
            hasPhysicalSlant: face.Descriptor.Slant != OfficeFontSlant.Normal,
            hasPhysicalWeight: face.Descriptor.Weight >= 600).WithProgramFontNames();
        lock (SelectedSystemFacesLock) {
            if (SelectedSystemFaces.Count < MaxSelectedSystemFaces) SelectedSystemFaces[face] = selected;
        }
        return true;
    }

    private static OfficeFontFaceCollection? LoadSystemFaceCollection(string familyName) {
        foreach (string candidate in OfficeSystemFontFamilyAliases.Expand(OfficeFontFaceCollection.GetInstalledFamilyName(familyName))) {
            string normalizedCandidate = NormalizeFamilyKey(candidate);
            if (normalizedCandidate.Length == 0) continue;
            OfficeFontFaceCollection? faces = LoadSystemFaceCollection(candidate,
                SystemFontIndex.Value.Find(normalizedCandidate));
            if (faces == null) continue;
            if (!string.Equals(candidate, familyName, System.StringComparison.OrdinalIgnoreCase))
                faces.AddAlias(familyName, candidate);
            return faces;
        }
        return null;
    }

    private static OfficeFontFaceCollection? LoadSystemFaceCollection(
        string familyName,
        System.Collections.Generic.IEnumerable<string> fontFiles) {
        string normalizedFamily = NormalizeFamilyKey(familyName);
        if (normalizedFamily.Length == 0) return null;
        string[] acceptedPrefixes = BuildAcceptedFileNamePrefixes(normalizedFamily);
        var collection = new OfficeFontFaceCollection();
        var scores = new System.Collections.Generic.Dictionary<OfficeFontFaceDescriptor, int>();
        int inspectedFiles = 0;
        foreach (string fontFile in fontFiles) {
            if (inspectedFiles++ >= MaxSystemFontFilesToInspect) break;
            if (!TryReadSystemFontFaces(fontFile, normalizedFamily, acceptedPrefixes,
                    out System.Collections.Generic.List<SystemFontFaceCandidate>? candidates)
                || candidates == null) continue;
            foreach (SystemFontFaceCandidate candidate in candidates) {
                if (!HasUsableProgram(candidate.Data)) continue;
                OfficeFontFaceDescriptor descriptor = ReadSystemFaceDescriptor(candidate);
                if (scores.TryGetValue(descriptor, out int score) && score >= candidate.Score) continue;
                if (collection.TryAdd(familyName, candidate.Data, descriptor)) scores[descriptor] = candidate.Score;
            }
        }
        return collection.Faces.Count == 0 ? null : collection;
    }

    private static OfficeFontFaceDescriptor ReadSystemFaceDescriptor(SystemFontFaceCandidate candidate) {
        int weight = candidate.Kind is FontFaceKind.Bold or FontFaceKind.BoldItalic ? 700 : 400;
        double stretch = 100D;
        try {
            System.Collections.Generic.Dictionary<string, FontTableRecord> tables = ReadFontTableDirectory(candidate.Data);
            if (tables.TryGetValue("OS/2", out FontTableRecord os2) && os2.Length >= 8) {
                int declaredWeight = ReadUInt16(candidate.Data, os2.Offset + 4);
                if (declaredWeight >= 1 && declaredWeight <= 1000 && (weight != 700 || declaredWeight != 400)) weight = declaredWeight;
                int widthClass = ReadUInt16(candidate.Data, os2.Offset + 6);
                double[] stretches = { 0D, 50D, 62.5D, 75D, 87.5D, 100D, 112.5D, 125D, 150D, 200D };
                if (widthClass >= 1 && widthClass <= 9) stretch = stretches[widthClass];
            }
        } catch (System.NotSupportedException) {
            // The validated font program may omit optional style tables.
        }

        OfficeFontSlant slant = candidate.Kind is FontFaceKind.Italic or FontFaceKind.BoldItalic
            ? OfficeFontSlant.Italic
            : OfficeFontSlant.Normal;
        if (TryReadTrueTypeNameMetadata(candidate.Data, out TrueTypeNameMetadata? metadata)
            && metadata != null) {
            // Some collections expose "Regular" as their typographic subfamily for
            // every face. Use all face labels so an italic cannot replace its upright
            // sibling under the same numeric weight in the selection collection.
            string style = NormalizeFamilyKey(
                (metadata.TypographicSubfamilyName ?? string.Empty) + " "
                + (metadata.SubfamilyName ?? string.Empty) + " "
                + (metadata.FullName ?? string.Empty));
            if (style.Contains("oblique")) slant = OfficeFontSlant.Oblique;
            else if (style.Contains("italic")) slant = OfficeFontSlant.Italic;
        }
        if (TryReadSystemFontStyleFlags(candidate.Data, out _, out _, out _, out bool oblique)
            && oblique) slant = OfficeFontSlant.Oblique;
        return new OfficeFontFaceDescriptor(weight, stretch, slant);
    }
}
