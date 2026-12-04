namespace OfficeIMO.Pdf;

/// <summary>
/// Writes Mathematical Alphanumeric Symbols (U+1D400–U+1D7FF) that no available font covers as their base letter or
/// digit with bold or italic styling, so text such as an equation's linear form still renders. Characters a font covers
/// are kept as they are.
/// </summary>
internal static class PdfMathAlphanumericFallback {
    // Every character of the block is a surrogate pair with this high surrogate.
    private const char HighSurrogate = '\uD835';

    [ThreadStatic] private static bool t_probing;

    /// <summary>
    /// Returns the runs that replace <paramref name="run"/>, or null when the run has no mathematical alphanumeric
    /// character that needs replacing.
    /// </summary>
    internal static IReadOnlyList<PdfTextRun>? TrySplit(PdfTextRun run, PdfCreateOptions options, PdfStandardFont font) {
        string? text = run.Text;
        if (t_probing || text == null || text.IndexOf(HighSurrogate) < 0 || run.InlineElement != null
            || run.PlannedFontFallback != null || run.PreservesPaintedGlyphs) {
            return null;
        }

        List<PdfTextRun>? result = null;
        Dictionary<int, bool>? covered = null;
        int pending = 0;
        for (int index = 0; index < text.Length;) {
            if (!TryMap(text, index, out int scalar, out char baseCharacter, out bool bold, out bool italic)) {
                index++;
                continue;
            }
            covered ??= new Dictionary<int, bool>();
            if (!covered.TryGetValue(scalar, out bool isCovered)) {
                isCovered = IsCovered(run, text.Substring(index, 2), options, font);
                covered[scalar] = isCovered;
            }
            if (isCovered) {
                index += 2;
                continue;
            }

            result ??= new List<PdfTextRun>();
            if (index > pending) result.Add(run.WithText(text.Substring(pending, index - pending)));
            var replacement = new System.Text.StringBuilder().Append(baseCharacter);
            index += 2;
            // Neighbouring characters of the same style share one run.
            while (index < text.Length
                && TryMap(text, index, out int next, out char nextBase, out bool nextBold, out bool nextItalic)
                && nextBold == bold && nextItalic == italic
                && covered.TryGetValue(next, out bool nextCovered) && !nextCovered) {
                replacement.Append(nextBase);
                index += 2;
            }
            result.Add(run.WithText(replacement.ToString()).WithInheritedFontStyle(bold, italic));
            pending = index;
        }

        if (result == null) return null;
        if (pending < text.Length) result.Add(run.WithText(text.Substring(pending)));
        PdfTextFallbackPlan.KeepHorizontalOffsetOnFirstGeneratedRun(result);
        return result;
    }

    /// <summary>Expands <paramref name="runs"/> through <see cref="TrySplit"/>.</summary>
    internal static IEnumerable<PdfTextRun> Expand(IEnumerable<PdfTextRun> runs, PdfCreateOptions options, PdfStandardFont font) {
        foreach (PdfTextRun run in runs) {
            if (run != null && TrySplit(run, options, font) is { } parts) {
                foreach (PdfTextRun part in parts) yield return part;
            } else {
                yield return run!;
            }
        }
    }

    private static bool IsCovered(PdfTextRun run, string character, PdfCreateOptions options, PdfStandardFont font) {
        bool previous = t_probing;
        t_probing = true;
        try {
            return PdfTextDiagnostics.AnalyzeGeneratedTextRuns(new[] { run.WithText(character) }, options, font).Count == 0;
        } finally {
            t_probing = previous;
        }
    }

    // Unicode lays the block out as styled copies of A–Z and a–z, then the Greek alphabet, then the digits 0–9.
    internal static bool TryMap(string text, int index, out int scalar, out char baseCharacter, out bool bold, out bool italic) {
        scalar = 0;
        baseCharacter = '\0';
        bold = false;
        italic = false;
        if (index + 1 >= text.Length || text[index] != HighSurrogate || !char.IsLowSurrogate(text[index + 1])) return false;
        scalar = char.ConvertToUtf32(text[index], text[index + 1]);
        int offset = scalar - 0x1D400;
        if (offset < 0x2A4) {
            // Bold, italic, bold italic, script, bold script, fraktur, double-struck, bold fraktur, sans-serif,
            // sans-serif bold, sans-serif italic, sans-serif bold italic, monospace.
            int style = offset / 52;
            int letter = offset % 52;
            bold = style is 0 or 2 or 4 or 7 or 9 or 11;
            italic = style is 1 or 2 or 3 or 4 or 10 or 11;
            baseCharacter = (char)(letter < 26 ? 'A' + letter : 'a' + letter - 26);
            return true;
        }
        if (scalar is 0x1D6A4 or 0x1D6A5) {
            italic = true;
            baseCharacter = scalar == 0x1D6A4 ? 'ı' : 'ȷ';
            return true;
        }
        if (scalar >= 0x1D6A8 && scalar < 0x1D7CA) {
            // Bold, italic, bold italic, sans-serif bold, sans-serif bold italic; 58 characters each.
            int style = (scalar - 0x1D6A8) / 58;
            bold = style is 0 or 2 or 3 or 4;
            italic = style is 1 or 2 or 4;
            return TryGreekBase((scalar - 0x1D6A8) % 58, out baseCharacter);
        }
        if (scalar is 0x1D7CA or 0x1D7CB) {
            bold = true;
            baseCharacter = scalar == 0x1D7CA ? 'Ϝ' : 'ϝ';
            return true;
        }
        if (scalar >= 0x1D7CE && scalar <= 0x1D7FF) {
            // Bold, double-struck, sans-serif, sans-serif bold, monospace.
            int style = (scalar - 0x1D7CE) / 10;
            bold = style is 0 or 3;
            baseCharacter = (char)('0' + (scalar - 0x1D7CE) % 10);
            return true;
        }
        return false;
    }

    // Each Greek style holds capital Alpha–Omega (with the capital theta symbol after Rho), nabla, small alpha–omega,
    // the partial differential sign and the epsilon, theta, kappa, phi, rho and pi symbols.
    private static bool TryGreekBase(int position, out char baseCharacter) {
        const string Greek = "ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡϴΣΤΥΦΧΨΩ∇αβγδεζηθικλμνξοπρςστυφχψω∂ϵϑϰϕϱϖ";
        baseCharacter = position < Greek.Length ? Greek[position] : '\0';
        return baseCharacter != '\0';
    }
}
