namespace OfficeIMO.Pdf;

internal sealed partial class PdfAConverter {
    private static readonly string[] DefaultColorSpaceNames = { "DefaultGray", "DefaultRGB", "DefaultCMYK" };

    /// <summary>The resource names one content stream looks up, and the ones it and its nested content leave undefined.</summary>
    private sealed class ContentNames {
        internal HashSet<(string Category, string Name)> Used { get; } = new();
        internal List<(string Category, string Name, PdfDictionary? Resources, string Location, PdfObject Owner)> Undefined { get; } = new();

        internal void AddUndefined(string category, string name, PdfDictionary? resources, string location, PdfObject owner) {
            foreach (var known in Undefined) {
                if (known.Category == category && known.Name == name && ReferenceEquals(known.Resources, resources)) return;
            }
            Undefined.Add((category, name, resources, location, owner));
        }
    }

    private readonly Dictionary<(PdfObject Content, PdfObject? Resources), ContentNames> _contentNames = new(new ContentKeyComparer());
    private readonly List<ContentNames> _openContent = new();
    // The resources of the page and of every form, pattern or glyph being walked, outermost first.
    private readonly List<PdfDictionary?> _resourceContexts = new();
    private readonly Dictionary<PdfObject, (PdfDictionary Resources, HashSet<(string Category, string Name)> Names)> _adoptedResources = new(ReferenceComparer.Instance);
    // False while walking resources that no content stream paints with and soft masks; PDF/A validates neither.
    private bool _painted = true;

    /// <summary>Returns the resources an owner declares itself, or null when its content relies on the resources of what draws it.</summary>
    private PdfDictionary? OwnResources(PdfDictionary owner) => _adoptedResources.ContainsKey(owner) ? null :
        ResolveDictionary(owner.Items.TryGetValue("Resources", out PdfObject? value) ? value : null);

    private void NoteResourceName(ContentNames names, string category, string name, PdfDictionary? resources, string location, PdfObject owner) {
        names.Used.Add((category, name));
        if (!_painted || ResolveResourceObject(resources, category, name) is not null) return;
        foreach (ContentNames open in _openContent) open.AddUndefined(category, name, resources, location, owner);
        CheckUndefinedName(category, name, resources, location, owner);
    }

    /// <summary>
    /// Viewers disagree on whether a name missing from a stream's own resources is looked up in the resources of what draws it,
    /// so only names that do not draw can be copied from there.
    /// </summary>
    private void CheckUndefinedName(string category, string name, PdfDictionary? resources, string location, PdfObject owner) {
        for (int index = _resourceContexts.Count - 1; index >= 0; index--) {
            PdfDictionary? context = _resourceContexts[index];
            if (ReferenceEquals(context, resources) || ResolveResourceObject(context, category, name) is not PdfObject inherited) continue;
            if (category == "Properties" && resources is not null && ResolveDictionary(inherited) is PdfDictionary list && GetName(list, "Type") is not ("OCG" or "OCMD")) {
                if (ResolveResourceObject(resources, category, name) is PdfObject listed) {
                    if (SameValue(listed, inherited)) return;
                    AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location,
                        "The content uses the marked-content properties /" + name + ", which the pages that draw it define differently. " +
                        "PDF/A requires it to define its resources itself.", owner);
                } else if (Change(PdfAConversionChangeKind.StructureUpdated, location, "Listed the marked-content properties /" + name +
                        " in the resources of the content that uses them, as PDF/A requires.", owner)) {
                    CopyResource(context!, resources, category, name);
                }
                return;
            }
            AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location,
                "The content uses the " + category + " resource /" + name + ", which only the resources of the page or form that draws it define. " +
                "PDF/A forbids that, and viewers do not agree on what it draws.", owner);
            return;
        }
    }

    /// <summary>
    /// PDF/A requires content to name its resources itself. Content without a Resources entry gets one with exactly the entries
    /// it looks up in the resources it inherits, so it draws the same.
    /// </summary>
    private void AdoptResources(PdfDictionary owner, PdfDictionary? inherited, HashSet<(string Category, string Name)> used, string location, PdfObject ownerObject) {
        if (!_painted || used.Count == 0) return;
        if (!_adoptedResources.TryGetValue(owner, out var adopted)) {
            if (!used.Any(entry => ResolveResourceObject(inherited, entry.Category, entry.Name) is not null)) return;
            if (!Change(PdfAConversionChangeKind.StructureUpdated, location,
                    "Gave the content its own resource dictionary with the resources it uses from the page, as PDF/A requires.", ownerObject)) return;
            adopted = (new PdfDictionary(), new HashSet<(string, string)>());
            _adoptedResources.Add(owner, adopted);
            owner.Items["Resources"] = adopted.Resources;
        }
        // Default colour spaces apply without being named.
        foreach ((string category, string name) in used.Concat(DefaultColorSpaceNames.Select(static name => (Category: "ColorSpace", Name: name)))) {
            if (adopted.Names.Add((category, name))) {
                CopyResource(inherited, adopted.Resources, category, name);
            } else if (!SameValue(ResolveResourceObject(inherited, category, name), ResolveResourceObject(adopted.Resources, category, name))) {
                AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location,
                    "The content has no resources of its own and draws with a different " + category + " resource /" + name +
                    " in different places. PDF/A requires it to define its resources itself.", ownerObject);
            }
        }
    }

    /// <summary>A page whose content uses resources inherited from the page tree gets its own Resources entry naming the same dictionary.</summary>
    private void AdoptPageResources(PdfDictionary page, PdfDictionary? inherited, ContentNames names, string location) {
        if (inherited is null || ResolveDictionary(page.Items.TryGetValue("Resources", out PdfObject? own) ? own : null) is not null ||
            !names.Used.Any(entry => ResolveResourceObject(inherited, entry.Category, entry.Name) is not null) ||
            !Change(PdfAConversionChangeKind.StructureUpdated, location, "Wrote the page's inherited Resources entry on the page, as PDF/A requires.", page)) return;
        page.Items["Resources"] = ObjectNumberOf(inherited) is int number && _objects.TryGetValue(number, out PdfIndirectObject? indirect)
            ? new PdfReference(number, indirect.Generation) : inherited;
    }

    private void CopyResource(PdfDictionary? source, PdfDictionary target, string category, string name) {
        if (ResolveDictionary(source?.Items.TryGetValue(category, out PdfObject? group) == true ? group : null) is not PdfDictionary entries ||
            !entries.Items.TryGetValue(name, out PdfObject? value)) return;
        if (ResolveDictionary(target.Items.TryGetValue(category, out PdfObject? existing) ? existing : null) is not PdfDictionary targetEntries) {
            targetEntries = new PdfDictionary();
            target.Items[category] = targetEntries;
        }
        targetEntries.Items[name] = value;
    }

    /// <summary>True when two values are the same object or are written the same.</summary>
    private bool SameValue(PdfObject? first, PdfObject? second) =>
        SameValue(first, second, new HashSet<(PdfObject Content, PdfObject? Resources)>(new ContentKeyComparer()), 0);

    // One difference ends the whole comparison, so a pair that was already met needs no second look.
    private bool SameValue(PdfObject? first, PdfObject? second, HashSet<(PdfObject Content, PdfObject? Resources)> met, int depth) {
        first = Resolve(first);
        second = Resolve(second);
        if (ReferenceEquals(first, second)) return true;
        if (first is null || second is null || depth > 32) return false;
        if (first is PdfArray or PdfDictionary or PdfStream && !met.Add((first, second))) return true;
        switch (first) {
            case PdfNumber number:
                return second is PdfNumber otherNumber && number.Value.Equals(otherNumber.Value);
            case PdfName name:
                return second is PdfName otherName && name.Name == otherName.Name;
            case PdfBoolean flag:
                return second is PdfBoolean otherFlag && flag.Value == otherFlag.Value;
            case PdfStringObj text:
                return second is PdfStringObj otherText && text.RawBytes.SequenceEqual(otherText.RawBytes);
            case PdfArray array:
                if (second is not PdfArray otherArray || array.Items.Count != otherArray.Items.Count) return false;
                for (int index = 0; index < array.Items.Count; index++) {
                    if (!SameValue(array.Items[index], otherArray.Items[index], met, depth + 1)) return false;
                }
                return true;
            case PdfStream stream:
                return second is PdfStream otherStream && stream.DataLength == otherStream.DataLength &&
                    SameEntries(stream.Dictionary, otherStream.Dictionary, met, depth) && stream.Data.SequenceEqual(otherStream.Data);
            case PdfDictionary dictionary:
                return second is PdfDictionary otherDictionary && SameEntries(dictionary, otherDictionary, met, depth);
            default:
                return false;
        }
    }

    private bool SameEntries(PdfDictionary first, PdfDictionary second, HashSet<(PdfObject Content, PdfObject? Resources)> met, int depth) {
        if (first.Items.Count != second.Items.Count) return false;
        foreach (KeyValuePair<string, PdfObject> entry in first.Items) {
            if (!second.Items.TryGetValue(entry.Key, out PdfObject? other) || !SameValue(entry.Value, other, met, depth + 1)) return false;
        }
        return true;
    }
}
