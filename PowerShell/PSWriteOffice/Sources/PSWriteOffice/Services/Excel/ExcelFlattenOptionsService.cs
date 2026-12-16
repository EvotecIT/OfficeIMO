using System.Globalization;

namespace PSWriteOffice.Services.Excel;

/// <summary>Maps the flattening parameters of the Excel table commands to the tabular input normalizer.</summary>
internal static class ExcelFlattenOptionsService {
    public static PowerShellObjectNormalizerOptions Create(string? collectionSeparator, string? dictionaryEntrySeparator, string? dictionaryKeyValueSeparator,
        int maxCollectionItems, int maxNestingDepth, CultureInfo? culture) {
        return new PowerShellObjectNormalizerOptions {
            CollectionSeparator = collectionSeparator ?? ", ",
            DictionaryEntrySeparator = dictionaryEntrySeparator ?? "; ",
            DictionaryKeyValueSeparator = dictionaryKeyValueSeparator ?? ": ",
            MaxCollectionItems = maxCollectionItems,
            MaxNestingDepth = maxNestingDepth,
            Culture = culture ?? CultureInfo.InvariantCulture
        };
    }
}
