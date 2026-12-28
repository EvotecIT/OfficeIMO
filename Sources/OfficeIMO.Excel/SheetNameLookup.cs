using System.Text;

namespace OfficeIMO.Excel;

internal static class SheetNameLookup
{
    internal static ExcelSheet? FindByRequestedName(IEnumerable<ExcelSheet> sheets, string requestedName)
    {
        return FindByRequestedName(sheets, requestedName, static sheet => sheet.Name);
    }

    internal static T? FindByRequestedName<T>(IEnumerable<T> sheets, string requestedName, Func<T, string?> sheetName) where T : class
    {
        T? normalizedMatch = null;
        foreach (T sheet in sheets)
        {
            string? name = sheetName(sheet);
            if (string.Equals(name, requestedName, StringComparison.OrdinalIgnoreCase)) return sheet;
            if (normalizedMatch == null && Matches(name, requestedName)) normalizedMatch = sheet;
        }
        return normalizedMatch;
    }

    /// <summary>The position of the sheet with this name, or else of the first one its normalized name selects; -1 without a match.</summary>
    internal static int IndexOf<T>(IReadOnlyList<T> sheets, string requestedName, Func<T, string?> sheetName)
    {
        int normalizedMatch = -1;
        for (int index = 0; index < sheets.Count; index++)
        {
            string? name = sheetName(sheets[index]);
            if (string.Equals(name, requestedName, StringComparison.OrdinalIgnoreCase)) return index;
            if (normalizedMatch < 0 && Matches(name, requestedName)) normalizedMatch = index;
        }
        return normalizedMatch;
    }

    internal static int IndexOf(IReadOnlyList<string> sheetNames, string requestedName) => IndexOf(sheetNames, requestedName, static name => name);

    internal static string ResolveExistingOrRequested(IEnumerable<ExcelSheet> sheets, string requestedName)
    {
        return FindByRequestedName(sheets, requestedName)?.Name ?? requestedName;
    }

    internal static string ResolveExistingOrNormalizedOrRequested(IEnumerable<ExcelSheet> sheets, string requestedName)
    {
        return FindByRequestedName(sheets, requestedName)?.Name
               ?? NormalizeForLookup(requestedName)
               ?? requestedName;
    }

    internal static string BuildInternalLocation(IEnumerable<ExcelSheet> sheets, string requestedName, string targetA1, bool normalizeFallback = false)
    {
        string effectiveSheetName = normalizeFallback
            ? ResolveExistingOrNormalizedOrRequested(sheets, requestedName)
            : ResolveExistingOrRequested(sheets, requestedName);
        return $"'{ExcelSheet.EscapeSheetNameForLink(effectiveSheetName)}'!{targetA1}";
    }

    internal static string NormalizeExistingInternalLocation(IEnumerable<ExcelSheet> sheets, string location)
    {
        if (!TryParseSheetQualifiedReference(location, out string requestedName, out string targetA1, allowExternalWorkbookReferences: false))
        {
            return location;
        }

        return BuildInternalLocation(sheets, requestedName, targetA1);
    }

    internal static bool TryParseSheetQualifiedReference(
        string? value,
        out string sheetName,
        out string reference,
        bool allowExternalWorkbookReferences = true)
    {
        sheetName = string.Empty;
        reference = string.Empty;

        if (string.IsNullOrWhiteSpace(value))
        {
            return false;
        }

        string trimmedValue = value!;
        trimmedValue = trimmedValue.Trim();
        int bangIndex = FindSheetSeparator(trimmedValue);
        if (bangIndex <= 0 || bangIndex >= trimmedValue.Length - 1)
        {
            return false;
        }

        string sheetToken = trimmedValue.Substring(0, bangIndex).Trim();
        if (sheetToken.Length == 0)
        {
            return false;
        }

        if (!allowExternalWorkbookReferences && (sheetToken.IndexOf('[') >= 0 || sheetToken.IndexOf(']') >= 0))
        {
            return false;
        }

        string requestedSheetName = UnquoteSheetName(sheetToken);
        if (requestedSheetName.Length == 0)
        {
            return false;
        }

        string trimmedReference = trimmedValue.Substring(bangIndex + 1).Trim();
        if (trimmedReference.Length == 0)
        {
            return false;
        }

        sheetName = requestedSheetName;
        reference = trimmedReference;
        return true;
    }

    internal static bool Matches(string? actualSheetName, string requestedName)
    {
        if (string.Equals(actualSheetName, requestedName, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        string? normalizedRequestedName = NormalizeForLookup(requestedName);
        return normalizedRequestedName != null
               && !string.Equals(normalizedRequestedName, requestedName, StringComparison.OrdinalIgnoreCase)
               && string.Equals(actualSheetName, normalizedRequestedName, StringComparison.OrdinalIgnoreCase);
    }

    internal static string? NormalizeForLookup(string? sheetName)
    {
        string baseName = (sheetName ?? string.Empty).Trim();
        baseName = baseName.Trim('\'', ' ');
        if (baseName.Length == 0)
        {
            return null;
        }

        var sb = new StringBuilder(baseName.Length);
        // Invalid characters become underscores, and runs of underscores collapse to one.
        foreach (char c in baseName)
        {
            char next = c == ':' || c == '\\' || c == '/' || c == '?' || c == '*' || c == '[' || c == ']' ? '_' : c;
            if (next == '_' && sb.Length > 0 && sb[sb.Length - 1] == '_')
            {
                continue;
            }

            sb.Append(next);
        }

        string cleaned = sb.ToString().Trim();
        cleaned = cleaned.Trim('_');
        if (cleaned.Length == 0)
        {
            return null;
        }

        return cleaned.Length > 31 ? ExcelSheetNameText.Truncate(cleaned, 31) : cleaned;
    }

    private static string UnquoteSheetName(string sheetToken)
    {
        string trimmedToken = sheetToken.Trim();
        if (trimmedToken.Length >= 2 && trimmedToken[0] == '\'' && trimmedToken[trimmedToken.Length - 1] == '\'')
        {
            return trimmedToken.Substring(1, trimmedToken.Length - 2).Replace("''", "'");
        }

        return trimmedToken;
    }

    /// <summary>True for text such as <c>Data!A1:Data!B2</c>, where a sheet name follows a reference. An exclamation mark in quotes belongs to the name.</summary>
    internal static bool HasSeveralSheetSeparators(string value) => FindSheetSeparator(value, out int count) >= 0 && count > 1;

    private static int FindSheetSeparator(string value) => FindSheetSeparator(value, out _);

    private static int FindSheetSeparator(string value, out int count)
    {
        count = 0;
        int separator = -1;
        bool quoted = false;
        for (int index = 0; index < value.Length; index++)
        {
            if (value[index] == '\'')
            {
                if (quoted && index + 1 < value.Length && value[index + 1] == '\'')
                {
                    index++;
                    continue;
                }
                quoted = !quoted;
            }
            else if (!quoted && value[index] == '!')
            {
                separator = index;
                count++;
            }
        }
        return quoted ? -1 : separator;
    }
}
