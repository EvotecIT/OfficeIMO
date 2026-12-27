namespace OfficeIMO.Pdf;

public sealed partial class PdfEmbeddedFontFamily {
    internal const int MaxSystemFontFilesToInspect = 8192;
    internal const int MaxSystemFontDirectoriesToInspect = 512;
    internal const int MaxSystemFontDirectoryDepth = 16;
    internal const long MaxSystemFontFileBytes = PdfFontInput.MaximumFontFaceBytes;
    internal const int MaxSystemFontFamilyCacheEntries = 32;
    private static readonly System.Collections.Generic.Dictionary<string, SystemFontFamilyCacheEntry> SystemFontFamilyCache =
        new(System.StringComparer.Ordinal);
    private static readonly object SystemFontFamilyCacheLock = new();
    // Presets ask for dozens of families that a system does not have. They keep no font data, so they take no place among
    // the loaded families. They are looked up again after a minute, as a font file can be unreadable for a while.
    private const int MaxMissingSystemFontFamilies = 1024;
    private static readonly long MissingSystemFontFamilyLifetime = 60 * System.Diagnostics.Stopwatch.Frequency;
    private static readonly System.Collections.Generic.Dictionary<string, long> MissingSystemFontFamilies =
        new(System.StringComparer.Ordinal);
    private static long _systemFontFamilyUse;
    private static readonly System.Lazy<SystemFontMetadataIndex> SystemFontIndex = new(
        BuildSystemFontMetadataIndex,
        System.Threading.LazyThreadSafetyMode.ExecutionAndPublication);

    /// <summary>
    /// Loads an installed TrueType font family from common operating-system font folders.
    /// </summary>
    /// <param name="familyName">Installed family name, for example <c>Arial</c>, <c>Segoe UI</c>, or <c>DejaVu Sans</c>.</param>
    /// <param name="pdfFamilyName">Optional family name to expose in generated PDF font resource names.</param>
    /// <returns>A reusable embedded font family backed by the discovered TrueType faces.</returns>
    /// <exception cref="System.IO.FileNotFoundException">No embeddable TrueType regular face was found for <paramref name="familyName"/>.</exception>
    public static PdfEmbeddedFontFamily FromSystem(string familyName, string? pdfFamilyName = null) {
        if (TryFromSystem(familyName, out PdfEmbeddedFontFamily? fontFamily, pdfFamilyName)) {
            return fontFamily!;
        }

        throw new System.IO.FileNotFoundException(
            "Could not find an embeddable TrueType font family named '" + familyName + "' in common system font folders.",
            familyName);
    }

    /// <summary>
    /// Attempts to load an installed TrueType font family from common operating-system font folders.
    /// </summary>
    /// <param name="familyName">Installed family name, for example <c>Arial</c>, <c>Segoe UI</c>, or <c>DejaVu Sans</c>.</param>
    /// <param name="fontFamily">When found, receives a reusable embedded font family backed by discovered TrueType faces.</param>
    /// <param name="pdfFamilyName">Optional family name to expose in generated PDF font resource names.</param>
    /// <returns><c>true</c> when an embeddable regular TrueType face was found; otherwise <c>false</c>.</returns>
    public static bool TryFromSystem(string familyName, out PdfEmbeddedFontFamily? fontFamily, string? pdfFamilyName = null) {
        Guard.NotNullOrWhiteSpace(familyName, nameof(familyName));
        string requestedFamily = familyName.Trim();
        string normalizedFamily = NormalizeFamilyKey(requestedFamily);
        if (normalizedFamily.Length == 0) {
            fontFamily = null;
            return false;
        }
        string exposedFamily = string.IsNullOrWhiteSpace(pdfFamilyName) ? requestedFamily : pdfFamilyName!.Trim();
        string cacheKey = normalizedFamily + "\0" + exposedFamily;
        fontFamily = null;
        long now = System.Diagnostics.Stopwatch.GetTimestamp();
        bool added = false;
        SystemFontFamilyCacheEntry entry;
        lock (SystemFontFamilyCacheLock) {
            if (!SystemFontFamilyCache.TryGetValue(cacheKey, out entry!)) {
                // The name as given: a generic name such as system-ui has substitutes that systemui does not.
                if (MissingSystemFontFamilies.TryGetValue(requestedFamily, out long missingSince)
                    && now - missingSince <= MissingSystemFontFamilyLifetime) return false;
                added = true;
                entry = new SystemFontFamilyCacheEntry(() => ResolveSystemFontFamily(requestedFamily, exposedFamily));
                SystemFontFamilyCache.Add(cacheKey, entry);
            }
            entry.LastUse = ++_systemFontFamilyUse;
        }

        fontFamily = entry.FontFamily;
        if (fontFamily != null && !added) return true;
        lock (SystemFontFamilyCacheLock) {
            if (fontFamily != null) {
                // Only a family that was loaded takes the place of another one.
                while (SystemFontFamilyCache.Count > MaxSystemFontFamilyCacheEntries) {
                    SystemFontFamilyCache.Remove(SystemFontFamilyCache.OrderBy(cached => cached.Value.LastUse).First().Key);
                }
                return true;
            }
            if (MissingSystemFontFamilies.Count >= MaxMissingSystemFontFamilies) MissingSystemFontFamilies.Clear();
            MissingSystemFontFamilies[requestedFamily] = now;
            if (SystemFontFamilyCache.TryGetValue(cacheKey, out SystemFontFamilyCacheEntry? current) && ReferenceEquals(current, entry)) {
                SystemFontFamilyCache.Remove(cacheKey);
            }
        }
        return false;
    }

    private static PdfEmbeddedFontFamily? ResolveSystemFontFamily(string requestedFamily, string exposedFamily) {
        string installedFamily = OfficeIMO.Drawing.OfficeFontFaceCollection.GetInstalledFamilyName(requestedFamily);
        bool generatedName = installedFamily.Length != requestedFamily.Length && exposedFamily == requestedFamily;
        foreach (string candidate in OfficeIMO.Drawing.OfficeSystemFontFamilyAliases.Expand(installedFamily)) {
            // The PostScript name of a family's regular face, such as ArialMT, names the family with its bold and italic faces.
            string family = SystemFontIndex.Value.GetFamilyOfRegularFace(NormalizeFamilyKey(candidate)) ?? candidate;
            string normalizedCandidate = NormalizeFamilyKey(family);
            if (normalizedCandidate.Length == 0) continue;
            System.Collections.Generic.IReadOnlyList<string> files = SystemFontIndex.Value.Find(normalizedCandidate);
            if (TryFromSystemFontFiles(family, files, out PdfEmbeddedFontFamily? embedded, exposedFamily))
                return generatedName ? embedded!.WithProgramFontNames() : embedded;
        }
        return null;
    }

    private static SystemFontMetadataIndex BuildSystemFontMetadataIndex() {
        var filesByFamily = new System.Collections.Generic.Dictionary<string, System.Collections.Generic.List<string>>(System.StringComparer.Ordinal);
        var familyNames = new System.Collections.Generic.HashSet<string>(System.StringComparer.Ordinal);
        var regularFaceFamilies = new System.Collections.Generic.Dictionary<string, string>(System.StringComparer.Ordinal);
        var fallbackFiles = new System.Collections.Generic.List<string>();
        int inspectedFiles = 0;
        foreach (string path in EnumerateSystemTrueTypeFontFiles()) {
            if (inspectedFiles++ >= MaxSystemFontFilesToInspect) break;
            fallbackFiles.Add(path);
        }
        // Each probe opens a file and reads a few small ranges, so the scan is bound by file opens.
        // Probing in parallel and merging in enumeration order builds the same index sooner.
        var probed = new System.Collections.Generic.List<TrueTypeNameMetadata>?[fallbackFiles.Count];
        try {
            // Keep the probe small so a host's thread pool isn't taken over by a font scan.
            var parallelOptions = new System.Threading.Tasks.ParallelOptions {
                MaxDegreeOfParallelism = System.Math.Max(1, System.Math.Min(4, System.Environment.ProcessorCount))
            };
            System.Threading.Tasks.Parallel.For(0, fallbackFiles.Count, parallelOptions, index => {
                if (TryReadSystemFontNameMetadata(fallbackFiles[index],
                        out System.Collections.Generic.List<TrueTypeNameMetadata>? faces, out _)) probed[index] = faces;
            });
        } catch (System.AggregateException exception) when (exception.InnerExceptions.Count > 0) {
            // Surface a probe failure as the sequential scan did.
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(exception.InnerExceptions[0]).Throw();
        }
        for (int fileIndex = 0; fileIndex < fallbackFiles.Count; fileIndex++) {
            string path = fallbackFiles[fileIndex];
            System.Collections.Generic.List<TrueTypeNameMetadata>? metadataFaces = probed[fileIndex];
            if (metadataFaces == null) continue;
            foreach (TrueTypeNameMetadata metadata in metadataFaces) {
                foreach (string alias in metadata.FamilyAliases.Concat(metadata.TypographicFamilyAliases)) familyNames.Add(NormalizeFamilyKey(alias));
                if (!string.IsNullOrWhiteSpace(metadata.PostScriptName) && !string.IsNullOrWhiteSpace(metadata.FamilyName) &&
                    string.Equals(metadata.SubfamilyName, "Regular", System.StringComparison.OrdinalIgnoreCase)) {
                    string postScriptKey = NormalizeFamilyKey(metadata.PostScriptName!);
                    if (!regularFaceFamilies.ContainsKey(postScriptKey)) regularFaceFamilies.Add(postScriptKey, metadata.FamilyName!);
                }
                foreach (string? name in metadata.GetFamilyNames().Concat(metadata.GetFaceNames())) {
                    if (string.IsNullOrWhiteSpace(name)) continue;
                    string key = NormalizeFamilyKey(name!);
                    if (!filesByFamily.TryGetValue(key, out System.Collections.Generic.List<string>? files)) {
                        files = new System.Collections.Generic.List<string>();
                        filesByFamily.Add(key, files);
                    }
                    if (!files.Contains(path, System.StringComparer.OrdinalIgnoreCase)) files.Add(path);
                }
            }
        }
        foreach (string familyName in familyNames) regularFaceFamilies.Remove(familyName);
        return new SystemFontMetadataIndex(filesByFamily, regularFaceFamilies, fallbackFiles);
    }

    internal static bool TryFromSystemFontFiles(
        string familyName,
        System.Collections.Generic.IEnumerable<string> fontFiles,
        out PdfEmbeddedFontFamily? fontFamily,
        string? pdfFamilyName = null) {
        Guard.NotNullOrWhiteSpace(familyName, nameof(familyName));
        Guard.NotNull(fontFiles, nameof(fontFiles));
        string normalizedFamily = NormalizeFamilyKey(familyName);
        if (normalizedFamily.Length == 0) {
            fontFamily = null;
            return false;
        }
        string[] acceptedFileNamePrefixes = BuildAcceptedFileNamePrefixes(normalizedFamily);

        // A disagreement repeats the selection, so a one-pass sequence is buffered first.
        System.Collections.Generic.IEnumerable<string> files =
            fontFiles is System.Collections.Generic.IReadOnlyCollection<string> || fontFiles is System.Collections.Generic.ICollection<string>
                ? fontFiles
                : fontFiles.Take(MaxSystemFontFilesToInspect + 1).ToList();
        SystemFontFaceCandidate?[] faces = SelectSystemFontFaces(files, normalizedFamily, acceptedFileNamePrefixes, deferFileReads: true)
            ?? SelectSystemFontFaces(files, normalizedFamily, acceptedFileNamePrefixes, deferFileReads: false)!;
        SystemFontFaceCandidate? regularFace = faces[(int)FontFaceKind.Regular];
        SystemFontFaceCandidate? boldFace = faces[(int)FontFaceKind.Bold];
        SystemFontFaceCandidate? italicFace = faces[(int)FontFaceKind.Italic];
        SystemFontFaceCandidate? boldItalicFace = faces[(int)FontFaceKind.BoldItalic];
        if (regularFace == null && boldFace != null) {
            // A heavy family such as Arial Black ships only faces heavier than regular. Its lightest
            // face is the family's regular, and a bold run is emboldened on top of it.
            regularFace = boldFace;
            boldFace = null;
            if (italicFace == null) {
                italicFace = boldItalicFace;
                boldItalicFace = null;
            }
        }
        if (regularFace == null) {
            fontFamily = null;
            return false;
        }

        fontFamily = FromOwnedFaces(
            string.IsNullOrWhiteSpace(pdfFamilyName) ? familyName : pdfFamilyName!,
            regularFace.Data,
            boldFace?.Data,
            italicFace?.Data,
            boldItalicFace?.Data);
        return true;
    }

    /// <summary>
    /// Picks the best usable face of each kind, in file order. A family can span many installed files,
    /// such as every weight of a typeface. With <paramref name="deferFileReads"/>, a single-face file is
    /// scored from its name and OS/2 tables and read whole only when it could replace the current choice.
    /// Returns null when a deferred score disagrees with the file's own, so the caller repeats the
    /// selection reading every file.
    /// </summary>
    private static SystemFontFaceCandidate?[]? SelectSystemFontFaces(
        System.Collections.Generic.IEnumerable<string> fontFiles,
        string normalizedFamily,
        string[] acceptedFileNamePrefixes,
        bool deferFileReads) {
        var faces = new SystemFontFaceCandidate?[4];
        int inspectedFiles = 0;
        foreach (string fontFile in fontFiles) {
            if (inspectedFiles++ >= MaxSystemFontFilesToInspect) {
                break;
            }

            bool deferred = false;
            FontFaceKind predictedKind = FontFaceKind.Regular;
            int predictedScore = 0;
            if (deferFileReads && TryScoreSingleSystemFontFace(fontFile, normalizedFamily, out bool hasCandidate, out predictedKind, out predictedScore)) {
                if (!hasCandidate) continue;
                SystemFontFaceCandidate? current = faces[(int)predictedKind];
                if (current != null && predictedScore <= current.Score) continue;
                deferred = true;
            }

            if (!TryReadSystemFontFaces(fontFile, normalizedFamily, acceptedFileNamePrefixes, out System.Collections.Generic.List<SystemFontFaceCandidate>? candidates) ||
                candidates == null) {
                continue;
            }

            if (deferred && (candidates.Count != 1 || candidates[0].Kind != predictedKind || candidates[0].Score != predictedScore)) {
                return null;
            }

            for (int i = 0; i < candidates.Count; i++) {
                SystemFontFaceCandidate candidate = candidates[i];
                SelectBetterFace(ref faces[(int)candidate.Kind], candidate);
            }
        }

        return faces;
    }

    private static bool TryReadSystemFontFaces(string path, string normalizedMetadataFamily, string[] acceptedFileNamePrefixes, out System.Collections.Generic.List<SystemFontFaceCandidate>? candidates) {
        candidates = null;
        if (string.IsNullOrWhiteSpace(path)) {
            return false;
        }

        try {
            if (!System.IO.File.Exists(path) ||
                OfficeIMO.Internal.OfficeFileSystemLinks.IsLinkOrReparsePoint(path) ||
                GetOpenedFileLength(path) > MaxSystemFontFileBytes) {
                return false;
            }

            if (TryReadSystemFontNameMetadata(path,
                    out System.Collections.Generic.List<TrueTypeNameMetadata>? metadataFaces,
                    out bool inspectedAllFaces) &&
                inspectedAllFaces &&
                metadataFaces != null &&
                metadataFaces.Count > 0 &&
                !metadataFaces.Exists(metadata =>
                    GetMetadataFamilyMatchScore(metadata, normalizedMetadataFamily) >= 0)) {
                return false;
            }

            byte[] fileData = PdfFontInput.ReadFile(path);
            // Name tables already say which faces of a collection this family can use.
            System.Predicate<int>? selectedFace = inspectedAllFaces && metadataFaces != null
                ? index => index < metadataFaces.Count
                    && GetMetadataFamilyMatchScore(metadataFaces[index], normalizedMetadataFamily) >= 0
                : null;
            System.Collections.Generic.List<byte[]> fontPrograms = IsOpenTypeCffData(fileData)
                ? new System.Collections.Generic.List<byte[]> { fileData }
                : ExtractTrueTypeFontPrograms(fileData, selectedFace);
            var found = new System.Collections.Generic.List<SystemFontFaceCandidate>();
            for (int i = 0; i < fontPrograms.Count; i++) {
                if (TryReadSystemFontFace(path, fontPrograms[i], normalizedMetadataFamily, acceptedFileNamePrefixes, out SystemFontFaceCandidate? candidate) &&
                    candidate != null) {
                    found.Add(candidate);
                }
            }

            candidates = found;
            return found.Count > 0;
        } catch (System.Exception exception) when (
            exception is System.IO.IOException ||
            exception is System.UnauthorizedAccessException ||
            exception is System.NotSupportedException ||
            exception is System.ArgumentException ||
            exception is System.ArithmeticException ||
            exception is System.FormatException ||
            exception is System.IndexOutOfRangeException ||
            exception is System.InvalidOperationException) {
            return false;
        }
    }

    /// <summary>The length of the opened file. <see cref="System.IO.FileInfo.Length"/> would read the entry's attributes,
    /// which fails on iOS for system fonts (see <see cref="OfficeIMO.Internal.OfficeFileSystemLinks"/>).</summary>
    private static long GetOpenedFileLength(string path) {
        using var stream = new System.IO.FileStream(path, System.IO.FileMode.Open, System.IO.FileAccess.Read,
            System.IO.FileShare.ReadWrite | System.IO.FileShare.Delete, bufferSize: 1);
        return stream.Length;
    }

    private static bool TryReadSystemFontFace(string path, byte[] data, string normalizedMetadataFamily, string[] acceptedFileNamePrefixes, out SystemFontFaceCandidate? candidate) {
        candidate = null;
        try {
            if (TryReadTrueTypeNameMetadata(data, out TrueTypeNameMetadata? metadata, out bool nameTableAbsent) && metadata != null) {
                int familyScore = GetMetadataFamilyMatchScore(metadata, normalizedMetadataFamily);
                if (familyScore >= 0) {
                    FontFaceKind kind = ClassifyMetadataFace(metadata, data, out int metadataScore);
                    candidate = new SystemFontFaceCandidate(path, kind, metadataScore + familyScore, data);
                    return true;
                }

                return false;
            }

            // A present but rejected name table must not be bypassed by a matching filename.
            if (!nameTableAbsent) {
                return false;
            }

            string fileName = System.IO.Path.GetFileNameWithoutExtension(path);
            if (!TryClassifyFace(fileName, acceptedFileNamePrefixes, out FontFaceKind faceKind)) {
                return false;
            }

            candidate = new SystemFontFaceCandidate(path, faceKind, ScoreFileNameFace(faceKind), data);
            return true;
        } catch (System.Exception exception) when (
            exception is System.IO.IOException ||
            exception is System.UnauthorizedAccessException ||
            exception is System.NotSupportedException ||
            exception is System.ArgumentException ||
            exception is System.ArithmeticException ||
            exception is System.FormatException ||
            exception is System.IndexOutOfRangeException ||
            exception is System.InvalidOperationException) {
            return false;
        }
    }

    private static void SelectBetterFace(ref SystemFontFaceCandidate? current, SystemFontFaceCandidate candidate) {
        if ((current == null || candidate.Score > current.Score) && HasUsableProgram(candidate.Data)) {
            current = candidate;
        }
    }

    // Decoding a program is the expensive step, so it waits until a face would actually be used.
    private static bool HasUsableProgram(byte[] data) {
        try {
            if (IsOpenTypeCffData(data)) _ = PdfFontProgramCache.GetOpenTypeCff(data, fontNameOverride: null);
            else _ = PdfFontProgramCache.GetTrueType(data, fontNameOverride: null);
            return true;
        } catch (System.Exception exception) when (
            exception is System.IO.IOException ||
            exception is System.UnauthorizedAccessException ||
            exception is System.NotSupportedException ||
            exception is System.ArgumentException ||
            exception is System.ArithmeticException ||
            exception is System.FormatException ||
            exception is System.IndexOutOfRangeException ||
            exception is System.InvalidOperationException) {
            return false;
        }
    }

    private static bool IsOpenTypeCffData(byte[] data) => data.Length >= 4
        && data[0] == 'O' && data[1] == 'T' && data[2] == 'T' && data[3] == 'O';

    private static bool TryClassifyFace(string fileName, string[] acceptedPrefixes, out FontFaceKind faceKind) {
        string normalizedName = NormalizeFamilyKey(fileName);
        foreach (string prefix in acceptedPrefixes) {
            if (!normalizedName.StartsWith(prefix, System.StringComparison.Ordinal)) {
                continue;
            }

            string suffix = normalizedName.Substring(prefix.Length);
            faceKind = ClassifySuffix(suffix);
            return true;
        }

        faceKind = FontFaceKind.Regular;
        return false;
    }

    private static FontFaceKind ClassifySuffix(string suffix) {
        if (suffix.Length == 0 || suffix == "regular" || suffix == "r" || suffix == "mt") {
            return FontFaceKind.Regular;
        }

        if (suffix.Contains("bolditalic") || suffix.Contains("boldoblique") || suffix == "bi" || suffix == "z") {
            return FontFaceKind.BoldItalic;
        }

        if (suffix.Contains("italic") || suffix.Contains("oblique") || suffix == "i") {
            return FontFaceKind.Italic;
        }

        if (suffix.Contains("bold") || suffix == "bd" || suffix == "b") {
            return FontFaceKind.Bold;
        }

        return FontFaceKind.Regular;
    }

    private static int ScoreFileNameFace(FontFaceKind faceKind) =>
        faceKind == FontFaceKind.Regular ? 60 : 70;

    private static int GetMetadataFamilyMatchScore(TrueTypeNameMetadata metadata, string normalizedMetadataFamily) {
        if (!string.IsNullOrWhiteSpace(metadata.FamilyName) &&
            IsMetadataFamilyNameMatch(metadata.FamilyName!, normalizedMetadataFamily)) {
            return 200;
        }

        foreach (string alias in metadata.FamilyAliases) {
            if (IsMetadataFamilyNameMatch(alias, normalizedMetadataFamily)) {
                return 150;
            }
        }

        if (!string.IsNullOrWhiteSpace(metadata.TypographicFamilyName) &&
            IsMetadataFamilyNameMatch(metadata.TypographicFamilyName!, normalizedMetadataFamily)) {
            return 0;
        }

        foreach (string alias in metadata.TypographicFamilyAliases) {
            if (IsMetadataFamilyNameMatch(alias, normalizedMetadataFamily)) {
                return 0;
            }
        }

        foreach (string? faceName in metadata.GetFaceNames()) {
            if (string.IsNullOrWhiteSpace(faceName)) {
                continue;
            }

            if (IsMetadataFamilyNameMatch(faceName!, normalizedMetadataFamily)) {
                return 0;
            }
        }

        // Localized full and PostScript names remain accepted aliases, with
        // lower priority than an explicit family-name match.
        foreach (string alias in metadata.Aliases) {
            if (IsMetadataFamilyNameMatch(alias, normalizedMetadataFamily)) return 0;
        }

        return -1;
    }

    internal static bool IsMetadataFamilyNameMatch(string fontFamilyName, string requestedFamilyName) =>
        string.Equals(NormalizeFamilyKey(fontFamilyName), NormalizeFamilyKey(requestedFamilyName), System.StringComparison.Ordinal);

    private static FontFaceKind ClassifyMetadataFace(TrueTypeNameMetadata metadata, byte[] data, out int score) {
        bool hasStyleFlags = TryReadSystemFontStyleFlags(data, out int weight, out bool bold, out bool italic, out bool oblique);
        return ClassifyMetadataFace(metadata, hasStyleFlags, weight, bold, italic, oblique, out score);
    }

    private static FontFaceKind ClassifyMetadataFace(TrueTypeNameMetadata metadata, bool hasStyleFlags, int weight, bool bold, bool italic, bool oblique, out int score) {
        string primaryStyle = NormalizeFamilyKey(metadata.TypographicSubfamilyName ?? metadata.SubfamilyName ?? string.Empty);
        string fallbackStyle = NormalizeFamilyKey(
            (metadata.PostScriptName ?? string.Empty) + " " +
            (metadata.FullName ?? string.Empty));

        string style = primaryStyle.Length == 0 ? fallbackStyle : primaryStyle;
        FontFaceKind kind = ClassifyMetadataStyle(style, primaryStyle, out score);
        // Name-table style labels may be localized; OS/2 flags identify the face independently of language.
        if (hasStyleFlags) {
            // The bold faces of some macOS collections declare the regular weight and flags. Only this name differs.
            bold |= weight == 400 && NormalizeFamilyKey(metadata.SubfamilyName ?? string.Empty) is ("bold" or "bolditalic");
            score = 120 - System.Math.Min(80, System.Math.Abs(weight - (bold ? 700 : 400)) / 10);
            return bold
                ? (italic || oblique ? FontFaceKind.BoldItalic : FontFaceKind.Bold)
                : (italic || oblique ? FontFaceKind.Italic : FontFaceKind.Regular);
        }
        return kind;
    }

    private static bool TryReadSystemFontStyleFlags(byte[] data, out int weight, out bool bold, out bool italic, out bool oblique) {
        weight = 0;
        bold = false;
        italic = false;
        oblique = false;
        System.Collections.Generic.Dictionary<string, FontTableRecord> tables = ReadFontTableDirectory(data);
        if (!tables.TryGetValue("OS/2", out FontTableRecord os2) || os2.Length < 64) return false;
        return TryReadSystemFontStyleFlags(data, os2.Offset, out weight, out bold, out italic, out oblique);
    }

    private static bool TryReadSystemFontStyleFlags(byte[] data, int os2Offset, out int weight, out bool bold, out bool italic, out bool oblique) {
        bold = false;
        italic = false;
        oblique = false;
        int version = ReadUInt16(data, os2Offset);
        weight = ReadUInt16(data, os2Offset + 4);
        if (weight < 1 || weight > 1000) return false;
        int selection = ReadUInt16(data, os2Offset + 62);
        bold = weight >= 600 || (selection & 0x20) != 0;
        italic = (selection & 0x01) != 0;
        oblique = version >= 4 && (selection & 0x200) != 0;
        return true;
    }

    private static FontFaceKind ClassifyMetadataStyle(string style, string primaryStyle, out int score) {
        bool bold = ContainsAny(style, "bold", "semibold", "demibold", "black", "heavy");
        bool italic = ContainsAny(style, "italic", "oblique");
        if (bold && italic) {
            if (string.Equals(primaryStyle, "bolditalic", System.StringComparison.Ordinal) ||
                string.Equals(primaryStyle, "boldoblique", System.StringComparison.Ordinal)) {
                score = 120;
            } else if (primaryStyle.Contains("bold") && (primaryStyle.Contains("italic") || primaryStyle.Contains("oblique"))) {
                score = primaryStyle.Contains("semibold") || primaryStyle.Contains("demibold") ? 100 : 105;
            } else {
                score = 85;
            }

            return FontFaceKind.BoldItalic;
        }

        if (italic) {
            score = primaryStyle.Contains("italic") || primaryStyle.Contains("oblique") ? 105 : 80;
            return FontFaceKind.Italic;
        }

        if (bold) {
            score = string.Equals(primaryStyle, "bold", System.StringComparison.Ordinal) ? 105 : 80;
            return FontFaceKind.Bold;
        }

        if (primaryStyle.Length == 0 ||
            string.Equals(primaryStyle, "regular", System.StringComparison.Ordinal) ||
            string.Equals(primaryStyle, "normal", System.StringComparison.Ordinal) ||
            string.Equals(primaryStyle, "book", System.StringComparison.Ordinal) ||
            string.Equals(primaryStyle, "roman", System.StringComparison.Ordinal)) {
            score = 105;
            return FontFaceKind.Regular;
        }

        score = 55;
        return FontFaceKind.Regular;
    }

    internal static int GetMetadataStyleScore(string styleName) {
        string normalizedStyle = NormalizeFamilyKey(styleName);
        _ = ClassifyMetadataStyle(normalizedStyle, normalizedStyle, out int score);
        return score;
    }

    private static bool ContainsAny(string value, params string[] needles) {
        for (int i = 0; i < needles.Length; i++) {
            if (value.Contains(needles[i])) {
                return true;
            }
        }

        return false;
    }

    private static string[] BuildAcceptedFileNamePrefixes(string normalizedFamily) {
        if (normalizedFamily == "timesnewroman") {
            return new[] { "timesnewroman", "times" };
        }

        if (normalizedFamily == "couriernew") {
            return new[] { "couriernew", "cour" };
        }

        if (normalizedFamily == "segoeui") {
            return new[] { "segoeui", "segui" };
        }

        return new[] { normalizedFamily };
    }

    internal static string NormalizeFamilyKey(string value) {
        // Index building normalizes every name of every installed face; most are short and many are
        // already keys, so the common cases avoid a builder.
        bool normalized = true;
        foreach (char character in value) {
            if (!char.IsLetterOrDigit(character) || char.ToLowerInvariant(character) != character) {
                normalized = false;
                break;
            }
        }
        if (normalized) return value;

        char[] buffer = new char[value.Length];
        int length = 0;
        foreach (char character in value) {
            if (char.IsLetterOrDigit(character)) {
                buffer[length++] = char.ToLowerInvariant(character);
            }
        }

        return new string(buffer, 0, length);
    }

    private static System.Collections.Generic.IEnumerable<string> EnumerateSystemTrueTypeFontFiles() {
        var seenRoots = new System.Collections.Generic.HashSet<string>(System.StringComparer.OrdinalIgnoreCase);
        // A root can sit inside a later one (Supplemental inside /System/Library/Fonts); each file is probed once, where it first appears.
        // Enumeration returns each path spelled the same way, so an ordinal comparison keeps case-distinct files apart.
        var seenFiles = new System.Collections.Generic.HashSet<string>(System.StringComparer.Ordinal);
        foreach (string root in GetSystemFontRoots()) {
            if (root.Length == 0 || !seenRoots.Add(root) || !System.IO.Directory.Exists(root)) {
                continue;
            }

            foreach (string file in EnumerateTrueTypeFontFiles(root)) {
                if (seenFiles.Add(file)) yield return file;
            }
        }
    }

    internal static System.Collections.Generic.IEnumerable<string> GetSystemFontRoots() {
        string windows = System.Environment.GetFolderPath(System.Environment.SpecialFolder.Windows);
        if (!string.IsNullOrWhiteSpace(windows)) {
            yield return System.IO.Path.Combine(windows, "Fonts");
        }

        string localAppData = System.Environment.GetFolderPath(System.Environment.SpecialFolder.LocalApplicationData);
        if (!string.IsNullOrWhiteSpace(localAppData)) {
            yield return System.IO.Path.Combine(localAppData, "Microsoft", "Windows", "Fonts");
        }
        foreach (string root in OfficeIMO.Drawing.OfficeCloudFontFiles.GetRoots()) yield return root;

        yield return "/usr/share/fonts";
        yield return "/usr/local/share/fonts";

        string userProfile = System.Environment.GetFolderPath(System.Environment.SpecialFolder.UserProfile);
        if (!string.IsNullOrWhiteSpace(userProfile)) {
            yield return System.IO.Path.Combine(userProfile, ".local", "share", "fonts");
            yield return System.IO.Path.Combine(userProfile, ".fonts");
            yield return System.IO.Path.Combine(userProfile, "Library", "Fonts");
        }

        yield return "/Library/Fonts";
        // Office's bundled copy of a family wins over macOS's own top-level copy (Symbol, the
        // only such family), not over Supplemental, whose Arial and Times New Roman Office uses.
        yield return "/System/Library/Fonts/Supplemental";
        foreach (string root in OfficeIMO.Drawing.OfficeInstalledApplicationFonts.GetDirectories()) yield return root;
        yield return "/System/Library/Fonts";
    }

    internal static System.Collections.Generic.IEnumerable<string> EnumerateTrueTypeFontFiles(string root) {
        var directories = new System.Collections.Generic.Stack<(string Path, int Depth)>();
        var seenDirectories = new System.Collections.Generic.HashSet<string>(System.StringComparer.OrdinalIgnoreCase);
        directories.Push((root, 0));
        int inspectedDirectories = 0;

        while (directories.Count > 0 && inspectedDirectories < MaxSystemFontDirectoriesToInspect) {
            (string current, int depth) = directories.Pop();
            string canonicalPath;
            try {
                canonicalPath = System.IO.Path.GetFullPath(current);
                var directoryInfo = new System.IO.DirectoryInfo(canonicalPath);
                if (!directoryInfo.Exists ||
                    OfficeIMO.Internal.OfficeFileSystemLinks.IsLinkOrReparsePoint(directoryInfo) ||
                    !seenDirectories.Add(canonicalPath)) {
                    continue;
                }
            } catch (System.Exception exception) when (
                exception is System.IO.IOException ||
                exception is System.UnauthorizedAccessException ||
                exception is System.NotSupportedException ||
                exception is System.ArgumentException) {
                continue;
            }

            inspectedDirectories++;
            System.Collections.Generic.IEnumerable<string> files;
            try {
                files = System.IO.Directory.EnumerateFiles(canonicalPath);
            } catch (System.Exception exception) when (
                exception is System.IO.IOException ||
                exception is System.UnauthorizedAccessException) {
                files = System.Array.Empty<string>();
            }

            using (System.Collections.Generic.IEnumerator<string> enumerator = files.GetEnumerator()) {
                while (true) {
                    string file;
                    try {
                        if (!enumerator.MoveNext()) {
                            break;
                        }

                        file = enumerator.Current;
                    } catch (System.Exception exception) when (
                        exception is System.IO.IOException ||
                        exception is System.UnauthorizedAccessException) {
                        break;
                    }

                    string extension = System.IO.Path.GetExtension(file);
                    if (string.Equals(extension, ".ttf", System.StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(extension, ".otf", System.StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(extension, ".ttc", System.StringComparison.OrdinalIgnoreCase)) {
                        yield return file;
                    }
                }
            }

            if (depth >= MaxSystemFontDirectoryDepth) {
                continue;
            }

            System.Collections.Generic.IEnumerable<string> children;
            try {
                children = System.IO.Directory.EnumerateDirectories(canonicalPath);
            } catch (System.Exception exception) when (
                exception is System.IO.IOException ||
                exception is System.UnauthorizedAccessException) {
                continue;
            }

            using (System.Collections.Generic.IEnumerator<string> enumerator = children.GetEnumerator()) {
                while (directories.Count + inspectedDirectories < MaxSystemFontDirectoriesToInspect) {
                    try {
                        if (!enumerator.MoveNext()) {
                            break;
                        }

                        directories.Push((enumerator.Current, depth + 1));
                    } catch (System.Exception exception) when (
                        exception is System.IO.IOException ||
                        exception is System.UnauthorizedAccessException) {
                        break;
                    }
                }
            }
        }
    }

    private static System.Collections.Generic.Dictionary<string, FontTableRecord> ReadFontTableDirectory(byte[] data) {
        int numTables = ReadUInt16(data, 4);
        var tables = new System.Collections.Generic.Dictionary<string, FontTableRecord>(System.StringComparer.Ordinal);
        int recordOffset = 12;
        for (int index = 0; index < numTables; index++) {
            int offset = recordOffset + index * 16;
            EnsureRange(data, offset, 16);
            string tag = System.Text.Encoding.ASCII.GetString(data, offset, 4);
            uint tableOffset = ReadUInt32(data, offset + 8);
            uint tableLength = ReadUInt32(data, offset + 12);
            if (tableOffset > int.MaxValue || tableLength > int.MaxValue) {
                throw new System.NotSupportedException("TrueType font table offsets are too large.");
            }

            EnsureRange(data, (int)tableOffset, (int)tableLength);
            tables[tag] = new FontTableRecord((int)tableOffset, (int)tableLength);
        }

        return tables;
    }

    private static ushort ReadUInt16(byte[] data, int offset) {
        EnsureRange(data, offset, 2);
        return (ushort)((data[offset] << 8) | data[offset + 1]);
    }

    private static uint ReadUInt32(byte[] data, int offset) {
        EnsureRange(data, offset, 4);
        return ((uint)data[offset] << 24) |
            ((uint)data[offset + 1] << 16) |
            ((uint)data[offset + 2] << 8) |
            data[offset + 3];
    }

    private static void EnsureRange(byte[] data, int offset, int length) {
        if (offset < 0 || length < 0 || offset > data.Length - length) {
            throw new System.NotSupportedException("TrueType font table data is truncated or invalid.");
        }
    }

    private enum FontFaceKind {
        Regular,
        Bold,
        Italic,
        BoldItalic
    }

    private sealed class SystemFontFaceCandidate {
        public SystemFontFaceCandidate(string path, FontFaceKind kind, int score, byte[] data) {
            Path = path;
            Kind = kind;
            Score = score;
            Data = data;
        }

        public string Path { get; }

        public FontFaceKind Kind { get; }

        public int Score { get; }

        public byte[] Data { get; }
    }

    private sealed class SystemFontFamilyCacheEntry {
        private readonly System.Lazy<PdfEmbeddedFontFamily?> _fontFamily;

        internal SystemFontFamilyCacheEntry(System.Func<PdfEmbeddedFontFamily?> resolve) {
            _fontFamily = new System.Lazy<PdfEmbeddedFontFamily?>(resolve, System.Threading.LazyThreadSafetyMode.ExecutionAndPublication);
        }

        internal PdfEmbeddedFontFamily? FontFamily => _fontFamily.Value;
        internal long LastUse { get; set; }
    }

    private sealed class SystemFontMetadataIndex {
        private readonly System.Collections.Generic.IReadOnlyDictionary<string, System.Collections.Generic.List<string>> _filesByFamily;
        private readonly System.Collections.Generic.IReadOnlyDictionary<string, string> _regularFaceFamilies;
        private readonly System.Collections.Generic.IReadOnlyList<string> _allFiles;

        internal SystemFontMetadataIndex(
            System.Collections.Generic.IReadOnlyDictionary<string, System.Collections.Generic.List<string>> filesByFamily,
            System.Collections.Generic.IReadOnlyDictionary<string, string> regularFaceFamilies,
            System.Collections.Generic.IReadOnlyList<string> allFiles) {
            _filesByFamily = filesByFamily;
            _regularFaceFamilies = regularFaceFamilies;
            _allFiles = allFiles;
        }

        /// <summary>The family whose regular face has this PostScript name, when no installed family is called that.</summary>
        internal string? GetFamilyOfRegularFace(string normalizedName) =>
            _regularFaceFamilies.TryGetValue(normalizedName, out string? family) ? family : null;

        internal System.Collections.Generic.IReadOnlyList<string> Find(string normalizedFamily) {
            if (normalizedFamily.Length == 0) return System.Array.Empty<string>();
            if (_filesByFamily.TryGetValue(normalizedFamily, out System.Collections.Generic.List<string>? files)) return files;
            string[] prefixes = BuildAcceptedFileNamePrefixes(normalizedFamily);
            return _allFiles.Where(path => {
                string fileName = NormalizeFamilyKey(System.IO.Path.GetFileNameWithoutExtension(path));
                return prefixes.Any(prefix => fileName.StartsWith(prefix, System.StringComparison.Ordinal));
            }).ToArray();
        }
    }

    private readonly struct FontTableRecord {
        public FontTableRecord(int offset, int length) {
            Offset = offset;
            Length = length;
        }

        public int Offset { get; }

        public int Length { get; }
    }

}
