namespace OfficeIMO.Pdf;

/// <summary>Prepares the content of a Type 3 glyph description for the content parsers.</summary>
internal static class PdfType3GlyphContent {
    /// <summary>
    /// A glyph that starts with d1 declares only a shape and takes the colour of the text, so its colour operators have
    /// no effect (ISO 32000-1, 9.6.5). Returns the content with spaces in their place, which keeps every other offset.
    /// </summary>
    internal static byte[] IgnoreShapeColors(byte[] content, PdfReadLimits limits, CancellationToken cancellationToken) {
        byte[]? result = null;
        bool isShape = false, afterInlineImage = false;
        int previousEnd = 0;
        PdfContentStreamInterpreter.InterpretUntil(
            PdfContentSource.FromBytes(content),
            limits.MaxContentOperations,
            operation => {
                cancellationToken.ThrowIfCancellationRequested();
                int start = previousEnd;
                if (afterInlineImage) start = FindInlineImageEnd(content, start, operation.OperatorOffset);
                previousEnd = operation.OperatorOffset + operation.Name.Length;
                afterInlineImage = operation.InlineImage != null;
                switch (operation.Name) {
                    case "d1":
                        isShape = true;
                        return true;
                    case "g" or "G" or "rg" or "RG" or "k" or "K" or "cs" or "CS" or "sc" or "SC" or "scn" or "SCN" when isShape:
                        result ??= (byte[])content.Clone();
                        // Only operands and comments stand between two operators.
                        for (int index = start; index < previousEnd; index++) result[index] = (byte)' ';
                        return true;
                    default:
                        // The metrics operator comes first; a coloured glyph needs no further reading.
                        return isShape;
                }
            },
            maxNestingDepth: limits.MaxContentNestingDepth,
            maxOperands: limits.MaxContentOperands,
            maxGraphicsStateDepth: limits.MaxGraphicsStateDepth);
        return result ?? content;
    }

    private static int FindInlineImageEnd(byte[] content, int start, int end) {
        for (int index = end - 2; index > start; index--) {
            if (content[index] == (byte)'E' && content[index + 1] == (byte)'I' && IsWhiteSpace(content[index - 1])) return index + 2;
        }
        return end;
    }

    private static bool IsWhiteSpace(byte value) => value is 0 or 9 or 10 or 12 or 13 or 32;
}
