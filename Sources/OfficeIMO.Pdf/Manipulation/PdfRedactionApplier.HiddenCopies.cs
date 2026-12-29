using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

/// <summary>Removes copies of redacted content that no page shows: previews, alternate images, field values, unused drawing resources and comments.</summary>
internal static partial class PdfRedactionApplier {
    private static readonly string[] ImageSideDataKeys = { "Alternates", "Metadata", "PieceInfo", "OPI" };

    private static bool RemoveHiddenCopies(Dictionary<int, PdfIndirectObject> objects, PdfDictionary catalog, PdfReadDocument document, PdfRedactionArea[] areas,
        HashSet<PdfDictionary> removedWidgets, PdfReadLimits limits, HashSet<PdfStream> sourceStreamIdentities, System.Threading.CancellationToken cancellationToken) {
        bool changed = false;
        var pages = new List<PdfDictionary>();
        foreach (int pageNumber in areas.Select(static area => area.PageNumber).Distinct()) {
            if (objects.TryGetValue(document.Pages[pageNumber - 1].ObjectNumber, out PdfIndirectObject? item) && item.Value is PdfDictionary page) pages.Add(page);
        }

        foreach (PdfDictionary page in pages) {
            // A thumbnail is a picture of the page before redaction, and an editor's private data can hold the page itself.
            changed = page.Items.Remove("Thumb") || changed;
            changed = page.Items.Remove("PieceInfo") || changed;
        }

        foreach (PdfIndirectObject item in objects.Values) {
            if (item.Value is not PdfStream image || sourceStreamIdentities.Contains(image) ||
                !string.Equals(image.Dictionary.Get<PdfName>("Subtype")?.Name, "Image", StringComparison.Ordinal)) continue;
            foreach (string key in ImageSideDataKeys) changed = image.Dictionary.Items.Remove(key) || changed;
        }

        int nextObjectNumber = objects.Keys.Max() + 1;
        changed = ClearFieldsOfRemovedWidgets(objects, catalog, document, removedWidgets, limits, ref nextObjectNumber, cancellationToken) || changed;
        foreach (PdfDictionary page in pages) changed = RemoveContentComments(objects, page, limits, sourceStreamIdentities) || changed;
        foreach (PdfDictionary page in pages) {
            int pageNumber = objects.First(item => ReferenceEquals(item.Value.Value, page)).Key;
            changed = RemoveReplacedForms(objects, document.Objects, page, pageNumber, limits, sourceStreamIdentities) || changed;
        }
        // A replaced form still in the file would count as using its fonts and patterns.
        PdfObjectGraphPruner.PruneUnreachableObjects(objects, objects.First(item => ReferenceEquals(item.Value.Value, catalog)).Key, cancellationToken);
        return ClearUnusedDrawingResources(objects, pages, limits, sourceStreamIdentities) || changed;
    }

    /// <summary>
    /// Removing a widget leaves its value in the form. A field shown nowhere else goes with it; one that other pages
    /// still show stays, without the value.
    /// </summary>
    private static bool ClearFieldsOfRemovedWidgets(Dictionary<int, PdfIndirectObject> objects, PdfDictionary catalog, PdfReadDocument document,
        HashSet<PdfDictionary> removedWidgets, PdfReadLimits limits, ref int nextObjectNumber, System.Threading.CancellationToken cancellationToken) {
        if (removedWidgets.Count == 0) return false;
        var shown = new HashSet<PdfDictionary>();
        foreach (PdfReadPage readPage in document.Pages) {
            if (!objects.TryGetValue(readPage.ObjectNumber, out PdfIndirectObject? pageObject) || pageObject.Value is not PdfDictionary page ||
                PdfObjectLookup.Resolve(objects, page.Items.TryGetValue("Annots", out PdfObject? value) ? value : null) is not PdfArray annotations) continue;
            foreach (PdfObject annotation in annotations.Items) {
                if (PdfObjectLookup.Resolve(objects, annotation) is PdfDictionary dictionary) shown.Add(dictionary);
            }
        }

        PdfDictionary? form = ResolveDictionary(objects, catalog.Items.TryGetValue("AcroForm", out PdfObject? formValue) ? formValue : null);
        var visited = new HashSet<PdfDictionary>();
        var deleted = new HashSet<PdfDictionary>(removedWidgets);
        foreach (PdfDictionary widget in removedWidgets) {
            cancellationToken.ThrowIfCancellationRequested();
            var chain = new List<PdfDictionary> { widget };
            while (chain.Count <= MaximumFormFieldDepth && ResolveDictionary(objects, chain[chain.Count - 1].Items.TryGetValue("Parent", out PdfObject? parentValue) ? parentValue : null) is PdfDictionary parent &&
                !chain.Contains(parent)) chain.Add(parent);
            int fieldIndex = chain.FindIndex(static node => node.Items.ContainsKey("T"));
            // Without a name, the field is the outermost node that types or holds the value its widgets share.
            if (fieldIndex < 0) fieldIndex = Math.Max(0, chain.FindLastIndex(static node => node.Items.ContainsKey("FT") || FieldValueKeys.Any(node.Items.ContainsKey)));
            PdfDictionary field = chain[fieldIndex];
            if (!visited.Add(field)) continue;
            string? fieldType = chain.Select(node => TryReadName(objects, node, "FT")).FirstOrDefault(static type => type is not null);
            var members = new List<PdfDictionary> { field };
            CollectFieldMembers(objects, field, members, 0, includeNamed: field.Items.ContainsKey("T"));
            foreach (string key in FieldValueKeys) {
                // A group's value belongs to its other fields when this one has its own.
                PdfDictionary? group = chain.Take(fieldIndex + 1).Any(node => node.Items.ContainsKey(key)) ? null
                    : chain.Skip(fieldIndex + 1).FirstOrDefault(node => node.Items.ContainsKey(key));
                group?.Items.Remove(key);
                if (key == "V") group?.Items.Remove("I");
            }
            foreach (PdfDictionary owner in members) {
                foreach (string key in FieldValueKeys) owner.Items.Remove(key);
                owner.Items.Remove("I");
            }

            PdfDictionary[] remaining = members.Where(shown.Contains).ToArray();
            if (remaining.Length > 0) {
                deleted.Remove(field);
                foreach (PdfDictionary copy in remaining) {
                    if (string.Equals(fieldType, "Btn", StringComparison.Ordinal)) copy.Items["AS"] = new PdfName("Off");
                    else StripWidgetText(objects, copy, limits, ref nextObjectNumber);
                }
                continue;
            }

            foreach (PdfDictionary member in members) deleted.Add(member);
            // An empty group has nothing left to name.
            PdfDictionary child = field;
            for (int index = fieldIndex + 1; index < chain.Count; index++) {
                RemoveFromArray(objects, chain[index], "Kids", child);
                if (PdfObjectLookup.Resolve(objects, chain[index].Items.TryGetValue("Kids", out PdfObject? kids) ? kids : null) is PdfArray { Items.Count: > 0 }) break;
                child = chain[index];
                deleted.Add(child);
            }
            if (form is null) continue;
            foreach (PdfDictionary node in chain.Where(deleted.Contains)) {
                RemoveFromArray(objects, form, "Fields", node);
                RemoveFromArray(objects, form, "CO", node);
            }
        }

        foreach (PdfDictionary widget in removedWidgets) {
            foreach (string key in new[] { "AP", "MK", "TU", "TM", "Opt", "Contents", "RC" }) widget.Items.Remove(key);
        }
        if (form is not null && form.Items.ContainsKey("XFA")) {
            // XFA repeats every value of the form. A form that only exists as XFA can't lose it.
            if (PdfObjectLookup.Resolve(objects, catalog.Items.TryGetValue("NeedsRendering", out PdfObject? rendering) ? rendering : null) is PdfBoolean { Value: true })
                throw new InvalidOperationException("The redacted form field is stored in a dynamic XFA form, which cannot be changed safely.");
            form.Items.Remove("XFA");
        }

        var deletedNumbers = new HashSet<int>(objects.Values.Where(item => item.Value is PdfDictionary dictionary && deleted.Contains(dictionary)).Select(static item => item.ObjectNumber));
        PdfStructureTreeAnnotationPruner.RemoveAnnotationReferences(objects, deletedNumbers, cancellationToken);
        RemoveDeletedAnnotationLinks(objects, deletedNumbers, cancellationToken);
        foreach (PdfDictionary field in visited.Where(field => !deleted.Contains(field))) {
            foreach (PdfDictionary widget in removedWidgets) RemoveFromArray(objects, field, "Kids", widget);
        }
        foreach (int number in deletedNumbers) objects.Remove(number);
        return true;
    }

    private static void CollectFieldMembers(Dictionary<int, PdfIndirectObject> objects, PdfDictionary field, List<PdfDictionary> members, int depth, bool includeNamed) {
        if (depth > MaximumFormFieldDepth || PdfObjectLookup.Resolve(objects, field.Items.TryGetValue("Kids", out PdfObject? value) ? value : null) is not PdfArray kids) return;
        foreach (PdfObject item in kids.Items) {
            if (PdfObjectLookup.Resolve(objects, item) is not PdfDictionary kid || members.Contains(kid) || !includeNamed && kid.Items.ContainsKey("T")) continue;
            members.Add(kid);
            CollectFieldMembers(objects, kid, members, depth + 1, includeNamed);
        }
    }

    private static void RemoveFromArray(Dictionary<int, PdfIndirectObject> objects, PdfDictionary owner, string key, PdfDictionary target) {
        if (PdfObjectLookup.Resolve(objects, owner.Items.TryGetValue(key, out PdfObject? value) ? value : null) is PdfArray array)
            array.Items.RemoveAll(item => ReferenceEquals(PdfObjectLookup.Resolve(objects, item), target));
    }

    private static void StripWidgetText(Dictionary<int, PdfIndirectObject> objects, PdfDictionary widget, PdfReadLimits limits, ref int nextObjectNumber) {
        if (ResolveDictionary(objects, widget.Items.TryGetValue("AP", out PdfObject? value) ? value : null) is not PdfDictionary appearances) return;
        var rewritten = new PdfDictionary();
        foreach (KeyValuePair<string, PdfObject> entry in appearances.Items) {
            if (PdfObjectLookup.Resolve(objects, entry.Value) is PdfStream stream) rewritten.Items[entry.Key] = StripAppearanceText(objects, stream, limits, ref nextObjectNumber);
        }
        widget.Items["AP"] = rewritten;
    }

    private static bool RemoveContentComments(Dictionary<int, PdfIndirectObject> objects, PdfDictionary page, PdfReadLimits limits, HashSet<PdfStream> sourceStreamIdentities) {
        bool changed = false;
        foreach (PdfStream stream in EnumeratePagePaintingStreams(objects, page)) {
            if (stream.DecodingFailed || !StreamDecoder.TryDecode(stream, GetMutationDecodeLimit(stream, limits, sourceStreamIdentities), out byte[] decoded, objects)) continue;
            string content = PdfEncoding.Latin1GetString(decoded);
            string stripped = RemoveComments(content);
            if (stripped.Length == content.Length) continue;
            if (objects.Values.FirstOrDefault(item => ReferenceEquals(item.Value, stream)) is not PdfIndirectObject item) continue;
            objects[item.ObjectNumber] = new PdfIndirectObject(item.ObjectNumber, item.Generation, new PdfStream(CleanStreamDictionary(stream.Dictionary), PdfEncoding.Latin1GetBytes(stripped)));
            changed = true;
        }
        return changed;
    }

    /// <summary>
    /// Redacting a repeated form paints a copy of it. The page and the copies still list the original, which would stay
    /// readable, so a form the page painted before and no longer paints leaves their resources.
    /// </summary>
    private static bool RemoveReplacedForms(Dictionary<int, PdfIndirectObject> objects, Dictionary<int, PdfIndirectObject> source, PdfDictionary page, int pageNumber,
        PdfReadLimits limits, HashSet<PdfStream> sourceStreamIdentities) {
        if (!source.TryGetValue(pageNumber, out PdfIndirectObject? sourcePage) || sourcePage.Value is not PdfDictionary original) return false;
        var replaced = new HashSet<int>();
        var painted = new HashSet<int>();
        var owners = new HashSet<PdfDictionary>();
        if (!CollectPaintedForms(source, original, static (_, limits) => limits.MaxDecodedStreamBytes, limits, replaced, new HashSet<PdfDictionary>()) ||
            !CollectPaintedForms(objects, page, (stream, _) => GetMutationDecodeLimit(stream, limits, sourceStreamIdentities), limits, painted, owners)) return false;
        replaced.ExceptWith(painted);
        if (replaced.Count == 0) return false;
        bool changed = false;
        foreach (PdfDictionary owner in owners) {
            PdfDictionary? resources = ReferenceEquals(owner, page) ? GetInheritedDictionary(objects, page, "Resources") : ResolveDictionary(objects, owner.Items.TryGetValue("Resources", out PdfObject? own) ? own : null);
            if (resources is null || ResolveDictionary(objects, resources.Items.TryGetValue("XObject", out PdfObject? value) ? value : null) is not PdfDictionary xObjects) continue;
            string[] names = xObjects.Items.Where(entry => entry.Value is PdfReference reference && replaced.Contains(reference.ObjectNumber)).Select(static entry => entry.Key).ToArray();
            if (names.Length == 0) continue;
            // Other pages can share these dictionaries and still paint the form.
            resources = CloneDictionary(resources);
            xObjects = CloneDictionary(xObjects);
            foreach (string name in names) xObjects.Items.Remove(name);
            resources.Items["XObject"] = xObjects;
            owner.Items["Resources"] = resources;
            changed = true;
        }
        return changed;
    }

    /// <summary>Collects the forms a page paints, however deep, and the dictionaries whose resources they come from. Returns false when content can't be read.</summary>
    private static bool CollectPaintedForms(Dictionary<int, PdfIndirectObject> objects, PdfDictionary page, Func<PdfStream, PdfReadLimits, int> decodeLimit, PdfReadLimits limits,
        HashSet<int> painted, HashSet<PdfDictionary> owners) {
        var visited = new HashSet<(PdfStream Stream, PdfDictionary Resources)>();
        var pending = new Stack<(PdfStream Stream, PdfDictionary Resources)>();
        if (GetInheritedDictionary(objects, page, "Resources") is not PdfDictionary pageResources || !page.Items.TryGetValue("Contents", out PdfObject? contents)) return true;
        owners.Add(page);
        foreach (PdfReference reference in PdfPageContentReferences.Enumerate(objects, contents)) {
            if (PdfObjectLookup.TryGet(objects, reference, out PdfIndirectObject? indirect) && indirect.Value is PdfStream stream) pending.Push((stream, pageResources));
        }
        while (pending.Count > 0) {
            (PdfStream stream, PdfDictionary resources) = pending.Pop();
            if (!visited.Add((stream, resources))) continue;
            if (stream.DecodingFailed || !StreamDecoder.TryDecode(stream, decodeLimit(stream, limits), out byte[] decoded, objects)) return false;
            if (ResolveDictionary(objects, resources.Items.TryGetValue("XObject", out PdfObject? value) ? value : null) is not PdfDictionary xObjects) continue;
            // The source passed its limits already, and the marks painted since then must not count against them.
            foreach (string name in TextContentParser.ExtractFormInvocations(PdfEncoding.Latin1GetString(decoded), maxOperations: int.MaxValue, maxNestingDepth: limits.MaxContentNestingDepth,
                maxGraphicsStateDepth: limits.MaxGraphicsStateDepth, maxOperands: int.MaxValue).Select(static invocation => invocation.Name).Distinct(StringComparer.Ordinal)) {
                if (!TryGetFormXObject(objects, xObjects, name, out PdfReference reference, out PdfStream form)) continue;
                painted.Add(reference.ObjectNumber);
                PdfDictionary? own = ResolveDictionary(objects, form.Dictionary.Items.TryGetValue("Resources", out PdfObject? formResources) ? formResources : null);
                if (own is not null) owners.Add(form.Dictionary);
                pending.Push((form, own ?? resources));
            }
        }
        return true;
    }

    private static string RemoveComments(string content) {
        if (content.IndexOf('%') < 0) return content;
        var output = new StringBuilder(content.Length);
        int copied = 0, index = 0;
        while (index < content.Length) {
            SkipWhiteSpace(content, ref index);
            if (index >= content.Length) break;
            char current = content[index];
            int start = index;
            if (current == '%') {
                SkipComment(content, ref index);
                output.Append(content, copied, start - copied);
                // The line break after the comment stays and keeps the tokens apart.
                copied = index;
            } else if (current == '(') SkipLiteralString(content, ref index);
            else if (current == '<') {
                if (index + 1 < content.Length && content[index + 1] == '<') index += 2; else SkipHexString(content, ref index);
            } else if (current == '/') _ = ReadNameOperand(content, ref index);
            else if (IsNumberStart(current)) _ = ReadNumberOperand(content, ref index);
            else if (string.Equals(ReadOperator(content, ref index), "BI", StringComparison.Ordinal)) SkipInlineImage(content, ref index);
            if (index == start) index++;
        }
        return output.Append(content, copied, content.Length - copied).ToString();
    }

    /// <summary>The page's own content and every form it lists, however deep.</summary>
    private static List<PdfStream> EnumeratePagePaintingStreams(Dictionary<int, PdfIndirectObject> objects, PdfDictionary page) {
        var streams = new List<PdfStream>();
        if (page.Items.TryGetValue("Contents", out PdfObject? contents)) {
            foreach (PdfReference reference in PdfPageContentReferences.Enumerate(objects, contents)) {
                if (PdfObjectLookup.TryGet(objects, reference, out PdfIndirectObject? indirect) && indirect.Value is PdfStream stream) streams.Add(stream);
            }
        }
        var visited = new HashSet<PdfObject>();
        var pending = new Stack<PdfDictionary>();
        if (GetInheritedDictionary(objects, page, "Resources") is PdfDictionary resources) pending.Push(resources);
        while (pending.Count > 0) {
            PdfDictionary current = pending.Pop();
            if (!visited.Add(current) || ResolveDictionary(objects, current.Items.TryGetValue("XObject", out PdfObject? value) ? value : null) is not PdfDictionary xObjects) continue;
            foreach (PdfObject entry in xObjects.Items.Values) {
                if (PdfObjectLookup.Resolve(objects, entry) is not PdfStream form || !string.Equals(form.Dictionary.Get<PdfName>("Subtype")?.Name, "Form", StringComparison.Ordinal) || !visited.Add(form)) continue;
                streams.Add(form);
                if (ResolveDictionary(objects, form.Dictionary.Items.TryGetValue("Resources", out PdfObject? own) ? own : null) is PdfDictionary formResources) pending.Push(formResources);
            }
        }
        return streams;
    }

    /// <summary>
    /// Removing a painted shape leaves its pattern, soft mask or drawn font in the page resources, still readable. Content
    /// may keep selecting one without painting, so the entry stays and only what it draws goes.
    /// </summary>
    private static bool ClearUnusedDrawingResources(Dictionary<int, PdfIndirectObject> objects, IReadOnlyList<PdfDictionary> pages, PdfReadLimits limits, HashSet<PdfStream> sourceStreamIdentities) {
        // Resources can share one pattern or font dictionary, so what counts is whether any of them uses the entry.
        var usedByEntries = new Dictionary<PdfDictionary, HashSet<string>>();
        var inherited = new HashSet<string>(StringComparer.Ordinal);
        foreach ((PdfDictionary? resources, IReadOnlyList<PdfStream> streams) in EnumerateResourceOwners(objects)) {
            HashSet<string> used = resources is null ? inherited : new HashSet<string>(StringComparer.Ordinal);
            var content = new StringBuilder();
            foreach (PdfStream stream in streams) {
                // Content that can't be read may paint any entry, so nothing can be called unused.
                if (stream.DecodingFailed || !StreamDecoder.TryDecode(stream, GetMutationDecodeLimit(stream, limits, sourceStreamIdentities), out byte[] decoded, objects)) return false;
                content.Append(PdfEncoding.Latin1GetString(decoded)).Append('\n');
            }
            CollectPaintedResources(content.ToString(), limits, used);
            foreach (string category in new[] { "Pattern", "ExtGState", "Font" }) {
                if (resources is null || ResolveDictionary(objects, resources.Items.TryGetValue(category, out PdfObject? value) ? value : null) is not PdfDictionary entries) continue;
                if (usedByEntries.TryGetValue(entries, out HashSet<string>? existing)) existing.UnionWith(used); else usedByEntries[entries] = new HashSet<string>(used, StringComparer.Ordinal);
            }
        }

        bool changed = false;
        foreach (PdfDictionary page in pages) {
            var owners = new List<PdfDictionary>();
            if (GetInheritedDictionary(objects, page, "Resources") is PdfDictionary pageResources) owners.Add(pageResources);
            foreach (PdfStream form in EnumeratePagePaintingStreams(objects, page)) {
                if (ResolveDictionary(objects, form.Dictionary.Items.TryGetValue("Resources", out PdfObject? own) ? own : null) is PdfDictionary formResources) owners.Add(formResources);
            }
            foreach (PdfDictionary owner in owners.Distinct()) {
                Clear(owner, "Pattern", static (_, value) => value is PdfStream { Data.Length: > 0 }, static value => {
                    PdfDictionary dictionary = CleanStreamDictionary(((PdfStream)value).Dictionary);
                    dictionary.Items["Resources"] = new PdfDictionary();
                    return new PdfStream(dictionary, Array.Empty<byte>());
                });
                Clear(owner, "ExtGState", static (all, value) => value is PdfDictionary state && ResolveDictionary(all, state.Items.TryGetValue("SMask", out PdfObject? mask) ? mask : null) is not null, static value => {
                    PdfDictionary dictionary = CloneDictionary((PdfDictionary)value);
                    dictionary.Items["SMask"] = new PdfName("None");
                    return dictionary;
                });
                Clear(owner, "Font", static (_, value) => value is PdfDictionary font && string.Equals(font.Get<PdfName>("Subtype")?.Name, "Type3", StringComparison.Ordinal), static _ => CreateClearedFont());
            }
        }
        return changed;

        void Clear(PdfDictionary owner, string category, Func<Dictionary<int, PdfIndirectObject>, PdfObject, bool> applies, Func<PdfObject, PdfObject> replace) {
            if (ResolveDictionary(objects, owner.Items.TryGetValue(category, out PdfObject? value) ? value : null) is not PdfDictionary entries || !usedByEntries.TryGetValue(entries, out HashSet<string>? used)) return;
            foreach (KeyValuePair<string, PdfObject> entry in entries.Items.ToArray()) {
                string name = category + "/" + entry.Key;
                if (used.Contains(name) || inherited.Contains(name) || PdfObjectLookup.Resolve(objects, entry.Value) is not PdfObject resolved || !applies(objects, resolved)) continue;
                PdfObject replacement = replace(resolved);
                if (replacement is PdfStream) {
                    int number = objects.Keys.Max() + 1;
                    objects[number] = new PdfIndirectObject(number, 0, replacement);
                    entries.Items[entry.Key] = new PdfReference(number, 0);
                } else entries.Items[entry.Key] = replacement;
                changed = true;
            }
        }
    }

    private static PdfDictionary CreateClearedFont() => new() {
        Items = { ["Type"] = new PdfName("Font"), ["Subtype"] = new PdfName("Type1"), ["BaseFont"] = new PdfName("Helvetica") }
    };

    /// <summary>Whether a font is exactly what <see cref="ClearUnusedDrawingResources"/> leaves in place of a drawn one.</summary>
    internal static bool IsClearedFont(PdfDictionary font) => font.Items.Count == 3 && font.Get<PdfName>("Type")?.Name == "Font" &&
        font.Get<PdfName>("Subtype")?.Name == "Type1" && font.Get<PdfName>("BaseFont")?.Name == "Helvetica";

    private static void CollectPaintedResources(string content, PdfReadLimits limits, HashSet<string> used) {
        var saved = new Stack<(string? Fill, string? Stroke, string? Font, string[] States)>();
        string? fill = null, stroke = null, font = null;
        string[] states = Array.Empty<string>();
        // The source passed its limits already, and the marks painted since then must not count against them.
        PdfContentStreamInterpreter.Interpret(content, int.MaxValue, operation => {
            string? last = operation.Operands.Count > 0 ? operation.Operands[operation.Operands.Count - 1] as string : null;
            switch (operation.Name) {
                case "q": saved.Push((fill, stroke, font, states)); break;
                case "Q": if (saved.Count > 0) (fill, stroke, font, states) = saved.Pop(); break;
                case "scn": fill = last is null ? null : "Pattern/" + last; break;
                case "SCN": stroke = last is null ? null : "Pattern/" + last; break;
                case "cs": case "g": case "rg": case "k": case "sc": fill = null; break;
                case "CS": case "G": case "RG": case "K": case "SC": stroke = null; break;
                case "gs": if (last is not null) states = states.Concat(new[] { "ExtGState/" + last }).Distinct().ToArray(); break;
                case "Tf": font = operation.Operands.Count > 1 && operation.Operands[operation.Operands.Count - 2] is string name ? "Font/" + name : font; break;
                case "Do":
                    // A form starts with the font and colors in effect here.
                    if (font is not null) used.Add(font);
                    Paint(true, true);
                    break;
                case "sh": case "BI": Paint(true, false); break;
                case "f": case "F": case "f*": Paint(true, false); break;
                case "S": case "s": Paint(false, true); break;
                case "B": case "B*": case "b": case "b*": Paint(true, true); break;
                // Removed text can leave a TJ that only moves the pen.
                case "Tj": case "TJ": case "'": case "\"":
                    if (!operation.Operands.Any(HoldsGlyphs)) break;
                    if (font is not null) used.Add(font);
                    Paint(true, true);
                    break;
            }
        }, maxNestingDepth: limits.MaxContentNestingDepth, maxGraphicsStateDepth: limits.MaxGraphicsStateDepth, maxOperands: int.MaxValue);

        static bool HoldsGlyphs(object? operand) => operand is byte[] { Length: > 0 } ||
            operand is not (byte[] or string) && operand is System.Collections.IEnumerable items && items.Cast<object?>().Any(HoldsGlyphs);

        void Paint(bool fills, bool strokes) {
            if (fills && fill is not null) used.Add(fill);
            if (strokes && stroke is not null) used.Add(stroke);
            used.UnionWith(states);
        }
    }
}
