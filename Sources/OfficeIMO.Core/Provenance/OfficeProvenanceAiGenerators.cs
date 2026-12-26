namespace OfficeIMO.Provenance;

/// <summary>
/// Recognizes generative AI products named in generator fields such as XMP <c>xmp:CreatorTool</c> or EXIF <c>Software</c>, and
/// comments and descriptions that are nothing but such a label. A match means the producer declared the tool; it is not detection of how the content was made.
/// </summary>
internal static class OfficeProvenanceAiGenerators {
    // Product names only, matched case-insensitively as whole words, so "Firefly" alone or "Gemini" in an unrelated
    // product name does not match. Extend this list when a generator documents the name it writes.
    private static readonly string[] Names = {
        "Midjourney",
        "DALL-E", "DALL·E", "DALLE",
        "ChatGPT", "OpenAI",
        "Adobe Firefly",
        "Stable Diffusion", "StableDiffusion", "AUTOMATIC1111", "ComfyUI", "InvokeAI", "NovelAI", "Fooocus",
        "Google Gemini", "Google Imagen",
        "Bing Image Creator", "Microsoft Designer",
        "Leonardo.Ai", "Ideogram", "FLUX.1", "Recraft"
    };

    // Named only in labels such as the IPTC credit "Made with Google AI"; too general to look for inside other fields.
    private const string LabelOnlyName = "Google AI";

    // Words that can surround the product in a label without saying anything about the picture itself.
    private static readonly HashSet<string> LabelWords = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "a", "an", "the", "this", "was", "is", "ai", "image", "images", "picture", "photo", "artwork", "art",
        "generated", "created", "made", "edited", "produced", "rendered", "imagined", "drawn",
        "with", "by", "using", "in", "on", "via", "from", "and",
        "generator", "tool", "software", "model", "version", "app", "web", "ui", "webui", "xl", "pro", "ultra", "turbo", "max", "mini", "fast",
        "dev", "schnell", "google", "adobe", "microsoft", "s", "inc", "com", "www", "http", "https"
    };
    private const int MaximumLabelCharacters = 256;

    /// <summary>Whether <paramref name="value"/> names a generative AI product.</summary>
    internal static bool IsAiGenerator(string? value) => TryMatch(value, out _);

    /// <summary>
    /// Finds the generative AI product that <paramref name="value"/> names and returns it as listed here, so reports carry the product
    /// rather than the rest of the field, which can hold unrelated or private text.
    /// </summary>
    internal static bool TryMatch(string? value, out string product) {
        product = string.Empty;
        if (string.IsNullOrWhiteSpace(value)) return false;
        foreach (string name in Names) {
            if (IndexOfName(value!, name) < 0) continue;
            product = name;
            return true;
        }
        return false;
    }

    private static int IndexOfName(string value, string name) {
        int start = 0;
        while (start <= value.Length - name.Length) {
            int index = value.IndexOf(name, start, StringComparison.OrdinalIgnoreCase);
            if (index < 0) break;
            int end = index + name.Length;
            if ((index == 0 || !char.IsLetterOrDigit(value[index - 1])) &&
                (end == value.Length || !char.IsLetterOrDigit(value[end]))) return index;
            start = index + 1;
        }
        return -1;
    }

    /// <summary>
    /// Reads a free-text field such as a comment, description or credit as an AI label. The field counts when it says nothing but
    /// which AI product made the picture ("Made with Google AI", "DALL·E 3"), or when it holds a generation-settings record. A
    /// caption that only mentions a product stays a caption. Returns the product, <paramref name="fieldName"/> for a settings
    /// record without a product, or null when the field is no label.
    /// </summary>
    internal static string? DescribeLabel(string? text, string fieldName) {
        if (string.IsNullOrWhiteSpace(text)) return null;
        if (IsMidjourneyJob(text!)) return "Midjourney";
        if (IsSettingsRecord(text!)) return fieldName;
        if (text!.Length > MaximumLabelCharacters) return null;
        string? product = null;
        foreach (string name in Names.Concat(new[] { LabelOnlyName })) {
            int index;
            while ((index = IndexOfName(text, name)) >= 0) {
                product ??= name;
                text = text.Substring(0, index) + " " + text.Substring(index + name.Length);
            }
        }
        if (product == null) return null;
        int position = 0;
        while (position < text.Length) {
            int start = position;
            while (position < text.Length && char.IsLetterOrDigit(text[position])) position++;
            if (position == start) {
                position++;
                continue;
            }
            if (!IsLabelWord(text.Substring(start, position - start))) return null;
        }
        return product;
    }

    /// <summary>A filler word, or a version such as <c>3</c>, <c>v6</c> or <c>4o</c>.</summary>
    private static bool IsLabelWord(string word) {
        if (LabelWords.Contains(word)) return true;
        int digits = word.Length > 1 && (word[0] == 'v' || word[0] == 'V') ? 1 : 0;
        return word.Length <= 6 && char.IsDigit(word[digits]);
    }

    /// <summary>Midjourney ends the prompt it writes into descriptions with "Job ID: " and a GUID, with nothing after it.</summary>
    private static bool IsMidjourneyJob(string text) {
        const string marker = "Job ID: ";
        int index = text.LastIndexOf(marker, StringComparison.Ordinal);
        return index >= 0 && text.Length - index - marker.Length >= 36 &&
            Guid.TryParseExact(text.Substring(index + marker.Length, 36), "D", out _) &&
            text.Substring(index + marker.Length + 36).All(static character => character == '\0' || char.IsWhiteSpace(character));
    }

    /// <summary>
    /// The "Steps: …, Sampler: …, Seed: …" text of Stable Diffusion web UIs, or the JSON form with <c>steps</c>, <c>seed</c> and
    /// <c>sampler</c> members that NovelAI and similar tools write.
    /// </summary>
    private static bool IsSettingsRecord(string text) {
        bool Has(string value) => text.IndexOf(value, StringComparison.Ordinal) >= 0;
        bool HasNumber(string value) {
            for (int index = text.IndexOf(value, StringComparison.Ordinal); index >= 0; index = text.IndexOf(value, index + 1, StringComparison.Ordinal)) {
                int next = index + value.Length;
                if (next < text.Length && text[next] is >= '0' and <= '9') return true;
            }
            return false;
        }
        return HasNumber("Steps: ") && HasNumber("Seed: ") && (Has("Sampler: ") || Has("CFG scale: ")) ||
            HasJsonMember(text, "steps") && HasJsonMember(text, "seed") && HasJsonMember(text, "sampler");
    }

    /// <summary>Whether a text in braces has the quoted name with a colon after it. A sentence that quotes the name has neither.</summary>
    private static bool HasJsonMember(string text, string name) {
        string trimmed = text.Trim().Trim('\0');
        if (trimmed.Length < 2 || trimmed[0] != '{' || trimmed[trimmed.Length - 1] != '}') return false;
        string quoted = "\"" + name + "\"";
        for (int index = trimmed.IndexOf(quoted, StringComparison.Ordinal); index >= 0; index = trimmed.IndexOf(quoted, index + 1, StringComparison.Ordinal)) {
            int next = index + quoted.Length;
            while (next < trimmed.Length && char.IsWhiteSpace(trimmed[next])) next++;
            if (next < trimmed.Length && trimmed[next] == ':') return true;
        }
        return false;
    }

    /// <summary>Decodes a comment whose encoding is not declared: UTF-8 when it is valid UTF-8, otherwise Latin-1.</summary>
    internal static string DecodeText(byte[] data, int offset, int length) {
        try {
            return StrictUtf8.GetString(data, offset, length).TrimEnd('\0');
        } catch (System.Text.DecoderFallbackException) {
            return System.Text.Encoding.GetEncoding(28591).GetString(data, offset, length).TrimEnd('\0');
        }
    }

    private static readonly System.Text.UTF8Encoding StrictUtf8 = new System.Text.UTF8Encoding(false, true);

    /// <summary>
    /// Whether <paramref name="text"/> is a generation-settings record in the "Steps: …, Sampler: …, Seed: …" form that Stable
    /// Diffusion web UIs write into EXIF <c>UserComment</c>, or names an AI product.
    /// </summary>
    internal static bool IsAiGenerationRecord(string? text) =>
        text != null && (IsSettingsRecord(text) || IsAiGenerator(text));

    /// <summary>
    /// Whether an EXIF <c>UserComment</c> value is an AI generation record. A UTF-16 comment without a byte-order mark is read in
    /// both byte orders, because no byte count can decide the order for every text.
    /// </summary>
    internal static bool IsAiUserComment(byte[] data, int offset, int length) {
        if (IsAiGenerationRecord(DecodeUserComment(data, offset, length))) return true;
        if (length < 10 || !OfficeProvenanceBinary.MatchesAscii(data, offset, "UNICODE\0")) return false;
        int textOffset = offset + 8;
        int textLength = (length - 8) & ~1;
        if (data[textOffset] == 0xFE && data[textOffset + 1] == 0xFF || data[textOffset] == 0xFF && data[textOffset + 1] == 0xFE) return false;
        return IsAiGenerationRecord(System.Text.Encoding.BigEndianUnicode.GetString(data, textOffset, textLength)) ||
            IsAiGenerationRecord(System.Text.Encoding.Unicode.GetString(data, textOffset, textLength));
    }

    /// <summary>
    /// Decodes an EXIF <c>UserComment</c> value: an eight-byte character-code prefix followed by the text. ASCII, Unicode (UTF-16 in
    /// either byte order) and undefined (read as UTF-8) codes are supported; JIS and unknown codes return null.
    /// </summary>
    internal static string? DecodeUserComment(byte[] data, int offset, int length) {
        if (length < 8 || offset < 0 || offset > data.Length - length) return null;
        int textOffset = offset + 8;
        int textLength = length - 8;
        if (OfficeProvenanceBinary.MatchesAscii(data, offset, "ASCII\0\0\0")) {
            return System.Text.Encoding.ASCII.GetString(data, textOffset, textLength).TrimEnd('\0');
        }
        if (OfficeProvenanceBinary.MatchesAscii(data, offset, "UNICODE\0")) {
            if (textLength >= 2 && (data[textOffset] == 0xFE && data[textOffset + 1] == 0xFF || data[textOffset] == 0xFF && data[textOffset + 1] == 0xFE)) {
                System.Text.Encoding marked = data[textOffset] == 0xFE ? System.Text.Encoding.BigEndianUnicode : System.Text.Encoding.Unicode;
                int markedLength = textLength - 2;
                return marked.GetString(data, textOffset + 2, markedLength - markedLength % 2).TrimEnd('\0');
            }
            // Without a byte-order mark, the byte order with more zero high bytes is the one the text was written in.
            int evenZeros = 0, oddZeros = 0;
            for (int index = 0; index + 1 < textLength; index += 2) {
                if (data[textOffset + index] == 0) evenZeros++;
                if (data[textOffset + index + 1] == 0) oddZeros++;
            }
            System.Text.Encoding encoding = evenZeros > oddZeros ? System.Text.Encoding.BigEndianUnicode : System.Text.Encoding.Unicode;
            return encoding.GetString(data, textOffset, textLength - textLength % 2).TrimEnd('\0');
        }
        for (int index = 0; index < 8; index++) {
            if (data[offset + index] != 0) return null;
        }
        return System.Text.Encoding.UTF8.GetString(data, textOffset, textLength).TrimEnd('\0');
    }
}
