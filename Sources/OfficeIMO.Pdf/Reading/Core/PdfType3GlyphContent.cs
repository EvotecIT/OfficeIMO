namespace OfficeIMO.Pdf;

/// <summary>Prepares the content of a Type 3 glyph description for the content parsers.</summary>
internal static class PdfType3GlyphContent {
    /// <summary>
    /// A glyph that starts with d1 declares only a shape and takes the colour of the text, so its colour operators have
    /// no effect (ISO 32000-1, 9.6.5). Returns the content with spaces in their place, which keeps every other offset.
    /// </summary>
    internal static byte[] IgnoreShapeColors(byte[] content, PdfReadLimits limits, CancellationToken cancellationToken) {
        byte[]? result = null;
        bool isShape = false;
        PdfContentStreamInterpreter.InterpretUntil(
            PdfContentSource.FromBytes(content),
            limits.MaxContentOperations,
            operation => {
                cancellationToken.ThrowIfCancellationRequested();
                switch (operation.Name) {
                    case "d1":
                        isShape = true;
                        return true;
                    case "g" or "G" or "rg" or "RG" or "k" or "K" or "cs" or "CS" or "sc" or "SC" or "scn" or "SCN" when isShape:
                        result ??= (byte[])content.Clone();
                        Clear(result, operation);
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

    private static void Clear(byte[] content, PdfContentOperation operation) {
        int start = operation.OperatorOffset;
        for (int operand = operation.Operands.Count - 1; operand >= 0; operand--) {
            while (start > 0 && IsWhiteSpace(content[start - 1])) start--;
            if (operation.Operands[operand] is string) {
                while (start > 0 && content[start - 1] != (byte)'/') start--;
                if (start > 0) start--;
            } else {
                while (start > 0 && content[start - 1] is (>= (byte)'0' and <= (byte)'9') or (byte)'.' or (byte)'-' or (byte)'+') start--;
            }
        }
        for (int index = start; index < operation.OperatorOffset + operation.Name.Length; index++) content[index] = (byte)' ';
    }

    private static bool IsWhiteSpace(byte value) => value is 0 or 9 or 10 or 12 or 13 or 32;
}
