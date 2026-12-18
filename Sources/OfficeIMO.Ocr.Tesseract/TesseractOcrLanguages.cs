namespace OfficeIMO.Ocr.Tesseract;

/// <summary>Languages available through the typed Tesseract session and its checksum-pinned data catalog.</summary>
[Flags]
public enum TesseractOcrLanguages : ulong {
    /// <summary>No language is selected.</summary>
    None = 0,
    /// <summary>English.</summary>
    English = 1UL << 0,
    /// <summary>Polish.</summary>
    Polish = 1UL << 1,
    /// <summary>Arabic.</summary>
    Arabic = 1UL << 2,
    /// <summary>Chinese, simplified.</summary>
    ChineseSimplified = 1UL << 3,
    /// <summary>Chinese, traditional.</summary>
    ChineseTraditional = 1UL << 4,
    /// <summary>Czech.</summary>
    Czech = 1UL << 5,
    /// <summary>Danish.</summary>
    Danish = 1UL << 6,
    /// <summary>Dutch.</summary>
    Dutch = 1UL << 7,
    /// <summary>Finnish.</summary>
    Finnish = 1UL << 8,
    /// <summary>French.</summary>
    French = 1UL << 9,
    /// <summary>German.</summary>
    German = 1UL << 10,
    /// <summary>Modern Greek.</summary>
    Greek = 1UL << 11,
    /// <summary>Hebrew.</summary>
    Hebrew = 1UL << 12,
    /// <summary>Hindi.</summary>
    Hindi = 1UL << 13,
    /// <summary>Hungarian.</summary>
    Hungarian = 1UL << 14,
    /// <summary>Italian.</summary>
    Italian = 1UL << 15,
    /// <summary>Japanese.</summary>
    Japanese = 1UL << 16,
    /// <summary>Korean.</summary>
    Korean = 1UL << 17,
    /// <summary>Norwegian.</summary>
    Norwegian = 1UL << 18,
    /// <summary>Portuguese.</summary>
    Portuguese = 1UL << 19,
    /// <summary>Romanian.</summary>
    Romanian = 1UL << 20,
    /// <summary>Russian.</summary>
    Russian = 1UL << 21,
    /// <summary>Slovak.</summary>
    Slovak = 1UL << 22,
    /// <summary>Spanish.</summary>
    Spanish = 1UL << 23,
    /// <summary>Swedish.</summary>
    Swedish = 1UL << 24,
    /// <summary>Turkish.</summary>
    Turkish = 1UL << 25,
    /// <summary>Ukrainian.</summary>
    Ukrainian = 1UL << 26,
    /// <summary>Vietnamese.</summary>
    Vietnamese = 1UL << 27
}

/// <summary>Discoverable language catalog for dropdowns, command completion, and validation.</summary>
public static class TesseractOcrLanguageCatalog {
    private static readonly LanguageMapping[] Mappings = {
        new(TesseractOcrLanguages.English, "eng"),
        new(TesseractOcrLanguages.Polish, "pol"),
        new(TesseractOcrLanguages.Arabic, "ara"),
        new(TesseractOcrLanguages.ChineseSimplified, "chi_sim"),
        new(TesseractOcrLanguages.ChineseTraditional, "chi_tra"),
        new(TesseractOcrLanguages.Czech, "ces"),
        new(TesseractOcrLanguages.Danish, "dan"),
        new(TesseractOcrLanguages.Dutch, "nld"),
        new(TesseractOcrLanguages.Finnish, "fin"),
        new(TesseractOcrLanguages.French, "fra"),
        new(TesseractOcrLanguages.German, "deu"),
        new(TesseractOcrLanguages.Greek, "ell"),
        new(TesseractOcrLanguages.Hebrew, "heb"),
        new(TesseractOcrLanguages.Hindi, "hin"),
        new(TesseractOcrLanguages.Hungarian, "hun"),
        new(TesseractOcrLanguages.Italian, "ita"),
        new(TesseractOcrLanguages.Japanese, "jpn"),
        new(TesseractOcrLanguages.Korean, "kor"),
        new(TesseractOcrLanguages.Norwegian, "nor"),
        new(TesseractOcrLanguages.Portuguese, "por"),
        new(TesseractOcrLanguages.Romanian, "ron"),
        new(TesseractOcrLanguages.Russian, "rus"),
        new(TesseractOcrLanguages.Slovak, "slk"),
        new(TesseractOcrLanguages.Spanish, "spa"),
        new(TesseractOcrLanguages.Swedish, "swe"),
        new(TesseractOcrLanguages.Turkish, "tur"),
        new(TesseractOcrLanguages.Ukrainian, "ukr"),
        new(TesseractOcrLanguages.Vietnamese, "vie")
    };

    private static readonly TesseractOcrLanguages SupportedMask = Mappings.Aggregate(
        TesseractOcrLanguages.None,
        static (current, mapping) => current | mapping.Language);

    /// <summary>All languages exposed by the typed session helper.</summary>
    public static IReadOnlyList<TesseractOcrLanguages> Supported { get; } =
        Array.AsReadOnly(Mappings.Select(static mapping => mapping.Language).ToArray());

    internal static TesseractOcrLanguages Mask => SupportedMask;
    internal static IReadOnlyList<LanguageMapping> Entries => Mappings;

    internal sealed class LanguageMapping {
        internal LanguageMapping(TesseractOcrLanguages language, string code) {
            Language = language;
            Code = code;
        }

        internal TesseractOcrLanguages Language { get; }
        internal string Code { get; }
    }
}

/// <summary>Converts discoverable OCR language selections for advanced Tesseract APIs.</summary>
public static class TesseractOcrLanguageExtensions {
    /// <summary>Returns the Tesseract expression represented by one or more selected languages.</summary>
    public static string ToTesseractExpression(this TesseractOcrLanguages languages) {
        if (languages == TesseractOcrLanguages.None) {
            throw new ArgumentOutOfRangeException(nameof(languages), "Select at least one OCR language.");
        }
        if ((languages & ~TesseractOcrLanguageCatalog.Mask) != 0) {
            throw new ArgumentOutOfRangeException(nameof(languages), languages, "The OCR language selection contains an unsupported value.");
        }

        return string.Join(
            "+",
            TesseractOcrLanguageCatalog.Entries
                .Where(mapping => (languages & mapping.Language) != 0)
                .Select(static mapping => mapping.Code));
    }
}
