namespace OfficeIMO.Pdf;

internal static partial class PdfSyntax {
    private const int MaximumSimpleStructureDictionaryLength = 8_192;
    private const int MaximumSimpleStructureRoleLength = 128;
    private const int MaximumSimpleStructureChildReferences = 256;

    /// <summary>Recognizes direct structure fields in a classic dictionary already validated at load.</summary>
    internal static PdfSimpleStructureElement? ReadSimpleStructureElement(
        PdfByteContentText text, PdfDeferredObjectSummary summary, PdfReadLimits limits, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        long[] references = summary.References;
        if (summary.Length > MaximumSimpleStructureDictionaryLength || references.Length == 0 ||
            references.Length > MaximumSimpleStructureChildReferences + 2) return null;

        const string typeKey = "/Type";
        const string structureType = "/StructElem";
        int start = summary.Start;
        int end = start + summary.Length;
        int keyStart = SkipWhitespaceAndComments(text, start, end, cancellationToken);
        if (keyStart > end - typeKey.Length || !MatchesAt(text, keyStart, typeKey)) return null;
        int typeStart = SkipWhitespaceAndComments(text, keyStart + typeKey.Length, end, cancellationToken);
        if (typeStart >= end - structureType.Length || !MatchesAt(text, typeStart, structureType) ||
            !EndsBareToken(text[typeStart + structureType.Length])) return null;

        using var tokens = Tokenize(text, start, summary.Length, limits, true, cancellationToken);
        if (tokens.Count < 11) return null;

        // The classic summary starts after the opening delimiter and includes the closing delimiter.
        // Match the exact grammar here before assigning meaning to any recorded reference.
        int close = tokens.Count - 1;
        PdfToken role = tokens[3];
        if (!tokens[0].Equals(text, typeKey) || !tokens[1].Equals(text, structureType) ||
            !tokens[2].Equals(text, "/S") || role.Length is < 2 or > MaximumSimpleStructureRoleLength ||
            role.GetCharacter(text, 0) != '/' || !tokens[4].Equals(text, "/P") ||
            !tokens[7].Equals(text, "R") || !tokens[close].Equals(text, ">>")) return null;

        int keyIndex = 8;
        bool hasPageReference = tokens[keyIndex].Equals(text, "/Pg");
        if (hasPageReference) {
            if (close < 14 || !tokens[11].Equals(text, "R")) return null;
            keyIndex = 12;
        }

        if (keyIndex + 1 >= close || !tokens[keyIndex].Equals(text, "/K")) return null;
        int kidsIndex = keyIndex + 1;
        int kidsLength = close - kidsIndex;
        int childReferences = references.Length - (hasPageReference ? 2 : 1);
        if (childReferences < 0 || childReferences > MaximumSimpleStructureChildReferences) return null;

        int? markedContentId = null;
        if (kidsLength == 1) {
            if (childReferences != 0 ||
                !tokens[kidsIndex].TryParseInt32(text, out int id, cancellationToken) || id < 0) return null;
            markedContentId = id;
        } else if (kidsLength == 3 && tokens[kidsIndex + 2].Equals(text, "R")) {
            if (childReferences != 1) return null;
        } else {
            // In the validated array, every reference consumes three tokens. Other values,
            // including nested containers, would leave extra tokens.
            if (!tokens[kidsIndex].Equals(text, "[") || !tokens[close - 1].Equals(text, "]") ||
                kidsLength - 2 != 3 * childReferences) return null;
        }

        return new PdfSimpleStructureElement(DecodeNameToken(role, text, cancellationToken),
            hasPageReference, markedContentId, references);
    }
}

/// <summary>Direct structure fields and the validated references in token order.</summary>
internal sealed class PdfSimpleStructureElement {
    internal PdfSimpleStructureElement(string role, bool hasPageReference, int? markedContentId, long[] references) {
        Role = role;
        HasPageReference = hasPageReference;
        MarkedContentId = markedContentId;
        References = references;
    }

    internal string Role { get; }
    internal bool HasPageReference { get; }
    internal int? MarkedContentId { get; }
    internal long[] References { get; }

    /// <summary>The parent reference comes first, followed by the page reference when present.</summary>
    internal int FirstChildReference => HasPageReference ? 2 : 1;
}
