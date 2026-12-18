namespace OfficeIMO.OpenDocument;

/// <summary>OpenDocument document properties backed by `meta.xml`.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdfDocumentProperties {
    private readonly OdfDocument _owner;
    private readonly XElement _metadata;

    internal OdfDocumentProperties(OdfDocument owner) {
        _owner = owner;
        XDocument document = owner.Package.EnsureXml("meta.xml", OdfPackageTemplates.CreateMetadata(owner.Version), "text/xml");
        XElement root = document.Root ?? throw new InvalidDataException("OpenDocument metadata has no root element.");
        _metadata = root.Element(OdfNamespaces.Office + "meta") ?? new XElement(OdfNamespaces.Office + "meta");
        if (_metadata.Parent == null) {
            root.Add(_metadata);
            owner.MarkPartDirty("meta.xml");
        }
    }

    /// <summary>Document title.</summary>
    public string? Title { get => Get(OdfNamespaces.Dc + "title"); set => Set(OdfNamespaces.Dc + "title", value); }
    /// <summary>Document subject.</summary>
    public string? Subject { get => Get(OdfNamespaces.Dc + "subject"); set => Set(OdfNamespaces.Dc + "subject", value); }
    /// <summary>Document description.</summary>
    public string? Description { get => Get(OdfNamespaces.Dc + "description"); set => Set(OdfNamespaces.Dc + "description", value); }
    /// <summary>Author who created the document (<c>meta:initial-creator</c>).</summary>
    public string? Author { get => Get(OdfNamespaces.Meta + "initial-creator"); set => Set(OdfNamespaces.Meta + "initial-creator", value); }
    /// <summary>User who last modified the document (<c>dc:creator</c>).</summary>
    public string? LastModifiedBy { get => Get(OdfNamespaces.Dc + "creator"); set => Set(OdfNamespaces.Dc + "creator", value); }
    /// <summary>Primary document language.</summary>
    public string? Language { get => Get(OdfNamespaces.Dc + "language"); set => Set(OdfNamespaces.Dc + "language", value); }
    /// <summary>Producer recorded in the package.</summary>
    public string? Generator { get => Get(OdfNamespaces.Meta + "generator"); set => Set(OdfNamespaces.Meta + "generator", value); }

    /// <summary>When the document was created (<c>meta:creation-date</c>).</summary>
    public DateTimeOffset? Created {
        get => GetDate(OdfNamespaces.Meta + "creation-date");
        set => SetDate(OdfNamespaces.Meta + "creation-date", value);
    }

    /// <summary>When the document was last modified (<c>dc:date</c>).</summary>
    public DateTimeOffset? Modified {
        get => GetDate(OdfNamespaces.Dc + "date");
        set => SetDate(OdfNamespaces.Dc + "date", value);
    }

    /// <summary>
    /// Keywords stored as separate <c>meta:keyword</c> elements, read joined with <c>", "</c>. Setting splits on commas
    /// and semicolons and writes one element per keyword; null or empty removes them.
    /// </summary>
    public string? Keywords {
        get {
            List<string> keywords = _metadata.Elements(OdfNamespaces.Meta + "keyword")
                .Select(element => element.Value.Trim())
                .Where(value => value.Length > 0)
                .ToList();
            return keywords.Count == 0 ? null : string.Join(", ", keywords);
        }
        set {
            List<XElement> existing = _metadata.Elements(OdfNamespaces.Meta + "keyword").ToList();
            XElement? first = existing.Count > 0 ? existing[0] : null;
            var created = new List<XElement>();
            if (!string.IsNullOrWhiteSpace(value)) {
                foreach (string keyword in value!.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)) {
                    string trimmed = keyword.Trim();
                    if (trimmed.Length > 0) created.Add(new XElement(OdfNamespaces.Meta + "keyword", trimmed));
                }
            }
            if (first != null) first.AddBeforeSelf(created);
            else _metadata.Add(created);
            foreach (XElement element in existing) element.Remove();
            _owner.MarkPartDirty("meta.xml");
        }
    }

    /// <summary>Gets a custom `meta:user-defined` value.</summary>
    public string? GetCustomProperty(string name) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        XElement? element = _metadata.Elements(OdfNamespaces.Meta + "user-defined")
            .FirstOrDefault(item => string.Equals((string?)item.Attribute(OdfNamespaces.Meta + "name"), name, StringComparison.Ordinal));
        return element?.Value;
    }

    /// <summary>Adds, replaces, or removes a custom metadata value.</summary>
    public void SetCustomProperty(string name, string? value) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        List<XElement> matches = _metadata.Elements(OdfNamespaces.Meta + "user-defined")
            .Where(item => string.Equals((string?)item.Attribute(OdfNamespaces.Meta + "name"), name, StringComparison.Ordinal))
            .ToList();
        if (value == null) {
            foreach (XElement match in matches) match.Remove();
        } else if (matches.Count > 0) {
            matches[0].Value = value;
            foreach (XElement duplicate in matches.Skip(1)) duplicate.Remove();
        } else {
            _metadata.Add(new XElement(OdfNamespaces.Meta + "user-defined",
                new XAttribute(OdfNamespaces.Meta + "name", name), value));
        }
        _owner.MarkPartDirty("meta.xml");
    }

    private string? Get(XName name) => _metadata.Element(name)?.Value;

    private void Set(XName name, string? value) {
        XElement? element = _metadata.Element(name);
        if (value == null) {
            element?.Remove();
        } else if (element == null) {
            _metadata.Add(new XElement(name, value));
        } else {
            element.Value = value;
        }
        _owner.MarkPartDirty("meta.xml");
    }

    private DateTimeOffset? GetDate(XName name) {
        string? value = Get(name);
        return DateTimeOffset.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out DateTimeOffset parsed) ? parsed : (DateTimeOffset?)null;
    }

    private void SetDate(XName name, DateTimeOffset? value) => Set(name, value?.ToString("o", CultureInfo.InvariantCulture));
}
