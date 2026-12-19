using OfficeIMO.Core.Internal;

namespace OfficeIMO.Xps;

public sealed partial class XpsDocument {
    /// <summary>Appends a page to the last fixed document, creating one when the sequence is empty. The size defaults to US Letter.</summary>
    public XpsPage AddPage(global::OfficeIMO.OfficePageSize? size = null, string language = "en-US") {
        ArgumentException.ThrowIfNullOrWhiteSpace(language);
        if (_documents.Count > 0) return _documents[_documents.Count - 1].AddPage(size, language);
        var document = new XpsFixedDocument(this, NewPartName("Documents/", "/FixedDocument.fdoc"), new XElement(XName.Get("FixedDocument", XpsPackage.Namespace(Format))));
        return document.InsertNewPage(0, size, language, attach: true);
    }
    /// <summary>Embeds a caller-provided font and returns its absolute package URI.</summary>
    /// <remarks>
    /// The font's OS/2 fsType embedding permission is checked first. Fonts whose licence forbids embedding (Restricted
    /// License without Preview &amp; Print or Editable) or permits only bitmap embedding are refused; Preview &amp; Print,
    /// Editable and Installable fonts are embedded whole. In a collection, every face must allow embedding.
    /// </remarks>
    /// <exception cref="ArgumentException">The data is too short to be a font, or its embedding permission forbids embedding it.</exception>
    public string AddFont(byte[] fontBytes, bool obfuscate = true) {
        ArgumentNullException.ThrowIfNull(fontBytes);
        if (fontBytes.Length < 32) throw new ArgumentException("A font program is required.", nameof(fontBytes));
        OfficeIMO.Drawing.OfficeFontEmbeddingPermissions.EnsureFileEmbeddingAllowed(fontBytes, nameof(fontBytes));
        string name = "Resources/Fonts/" + Guid.NewGuid().ToString("D") + (obfuscate ? ".odttf" : ".ttf");
        byte[] data = (byte[])fontBytes.Clone();
        if (obfuscate) XpsFontEncoding.Toggle(data, name);
        AddResource(name, data, obfuscate ? "application/vnd.ms-package.obfuscated-opentype" : "application/vnd.ms-opentype");
        return "/" + name;
    }
    /// <summary>Adds an immutable package resource. Existing parts cannot be overwritten through this API.</summary>
    public string AddResource(string partName, byte[] bytes, string contentType) {
        ArgumentNullException.ThrowIfNull(bytes);
        ArgumentException.ThrowIfNullOrWhiteSpace(contentType);
        string name = XpsPackage.PartName(partName);
        if (name == "[Content_Types].xml" || name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) || OfficeOpcPieceAssembler.HasPieceSuffix(name)) throw new ArgumentException("Reserved package part.", nameof(partName));
        if (bytes.Length > _limits.MaxPartBytes) throw Limit(nameof(XpsReadLimits.MaxPartBytes), _limits.MaxPartBytes, bytes.Length, "XPS resource limit exceeded.");
        if (_parts.Count >= _limits.MaxParts) throw Limit(nameof(XpsReadLimits.MaxParts), _limits.MaxParts, null, "XPS resource limit exceeded.");
        if (_parts.ContainsKey(name)) throw new ArgumentException("The resource already exists.", nameof(partName));
        byte[] copy = (byte[])bytes.Clone();
        _ = PrepareOutput(default, new Dictionary<string, byte[]> { [name] = copy }, new Dictionary<string, string> { [name] = contentType }, validateResources: false);
        _parts.Add(name, copy); _types.Add(name, contentType);
        return "/" + name;
    }
    internal int MaxPartBytes => _limits.MaxPartBytes;
    // Image parts are shared: identical bytes of the same type reuse the existing part.
    internal string AddImagePart(byte[] bytes, OfficeImageFormat format) {
        (string type, string extension) = format switch {
            OfficeImageFormat.Png => ("image/png", ".png"),
            OfficeImageFormat.Jpeg => ("image/jpeg", ".jpg"),
            OfficeImageFormat.Tiff => ("image/tiff", ".tif"),
            OfficeImageFormat.JpegXr => ("image/vnd.ms-photo", ".wdp"),
            _ => throw new NotSupportedException("XPS images must be PNG, JPEG, TIFF or JPEG XR.")
        };
        foreach (var part in _parts) {
            if (part.Value.Length == bytes.Length && _types.TryGetValue(part.Key, out string? existing) &&
                string.Equals(existing, type, StringComparison.OrdinalIgnoreCase) && part.Value.AsSpan().SequenceEqual(bytes))
                return "/" + part.Key;
        }
        return AddResource(NewPartName("Resources/Images/", extension), bytes, type);
    }
    /// <summary>Replaces an existing resource's encoded bytes, retaining its URI and content type. All references see the replacement.</summary>
    /// <remarks>Structural parts and relationships must be edited through their owning APIs. Obfuscated font data must already use the part's native encoding.</remarks>
    public void ReplaceResource(string partName, byte[] bytes) {
        ArgumentNullException.ThrowIfNull(bytes);
        string name = XpsPackage.PartName(partName);
        if (name == "[Content_Types].xml" || name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Use the owning API to edit structural package parts.", nameof(partName));
        _ = Part(name);
        string type = ContentType(name);
        if (type == XpsPackage.Type("fixedpage") || type == XpsPackage.Type("fixeddocument") || type == XpsPackage.Type("fixeddocumentsequence") ||
            type == XpsPackage.Type("documentstructure") || type == XpsPackage.Type("storyfragments"))
            throw new ArgumentException("Use the owning API to edit structural package parts.", nameof(partName));
        if (bytes.Length > _limits.MaxPartBytes)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Xps, "MaxPartBytes", _limits.MaxPartBytes, message: "XPS resource limit exceeded.");
        byte[] copy = (byte[])bytes.Clone();
        _ = PrepareOutput(default, new Dictionary<string, byte[]> { [name] = copy }, validateResources: false);
        _parts[name] = copy;
    }
    /// <summary>Returns a copy of a retained package resource.</summary>
    public byte[] GetPartBytes(string partName) => (byte[])Part(XpsPackage.PartName(partName)).Clone();
    /// <summary>Saves the document back to its associated file.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save keeps every package part.</returns>
    public OfficeConversionReport Save(XpsSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(_filePath ?? throw new InvalidOperationException("The document has no associated path."), options, cancellationToken);

    /// <summary>Saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save keeps every package part.</returns>
    public OfficeConversionReport Save(string path, XpsSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = XpsSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath("XPS", path, options, _pages.Count, saved => Encode(cancellationToken), cancellationToken, requireAtomicReplacement: true);
        _filePath = report.OutputPath;
        return report;
    }

    /// <summary>Saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save keeps every package part.</returns>
    public OfficeConversionReport Save(Stream stream, XpsSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = XpsSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream("XPS", stream, options, _pages.Count, saved => Encode(cancellationToken), cancellationToken);
    }

    /// <summary>Asynchronously saves the document back to its associated file.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save keeps every package part.</returns>
    public Task<OfficeConversionReport> SaveAsync(XpsSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(_filePath ?? throw new InvalidOperationException("The document has no associated path."), options, cancellationToken);

    /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save keeps every package part.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, XpsSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = XpsSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("XPS", path, options, _pages.Count, saved => Encode(cancellationToken), cancellationToken, requireAtomicReplacement: true).ConfigureAwait(false);
        _filePath = report.OutputPath;
        return report;
    }

    /// <summary>Asynchronously saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save keeps every package part.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, XpsSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = XpsSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync("XPS", stream, options, _pages.Count, saved => Encode(cancellationToken), cancellationToken);
    }

    /// <summary>Returns the document as encoded bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(XpsSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = XpsSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(Encode(cancellationToken), options);
    }

    private byte[] Encode(CancellationToken cancellationToken) {
        // Rewriting signed XML/ZIP bytes must never imply that signatures remain valid.
        if (_parts.Keys.Any(p => p.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase)) ||
            _types.Values.Any(t => t.IndexOf("digital-signature", StringComparison.OrdinalIgnoreCase) >= 0))
            throw new NotSupportedException("Saving digitally signed XPS packages is not supported; retain the original signed bytes.");
        var output = PrepareOutput(cancellationToken);
        using var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true)) {
            foreach (var item in output.OrderBy(p => p.Key, StringComparer.Ordinal)) {
                cancellationToken.ThrowIfCancellationRequested();
                var archiveEntry = zip.CreateEntry(item.Key, CompressionLevel.Optimal);
                archiveEntry.LastWriteTime = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var entry = archiveEntry.Open(); entry.Write(item.Value, 0, item.Value.Length);
            }
        }
        return stream.ToArray();
    }
    // The same prospective output is used by Save and bounded mutations, including generated OPC metadata.
    private Dictionary<string, byte[]> PrepareOutput(CancellationToken cancellationToken,
        IReadOnlyDictionary<string, byte[]>? replacements = null, IReadOnlyDictionary<string, string>? replacementTypes = null, XpsPage? pending = null, bool validateResources = true) {
        var output = new Dictionary<string, byte[]>(_parts, StringComparer.OrdinalIgnoreCase);
        if (replacements != null) foreach (var replacement in replacements) output[replacement.Key] = replacement.Value;
        IEnumerable<XpsPage> pages = _pageCache.Values;
        if (pending != null) pages = pages.Concat(new[] { pending });
        var dictionaryReferences = new Dictionary<string, IReadOnlyList<string>>(StringComparer.OrdinalIgnoreCase);
        int resourceReferences = 0;
        foreach (XpsPage page in pages) {
            cancellationToken.ThrowIfCancellationRequested();
            XElement? markup = null;
            if (replacements != null && replacements.TryGetValue(page.PartName, out var updated)) markup = XpsPackage.Xml(updated, _limits, cancellationToken);
            else output[page.PartName] = page.Serialize();
            string relName = page.PartName.Substring(0, page.PartName.LastIndexOf('/') + 1) + "_rels/" + Path.GetFileName(page.PartName) + ".rels";
            XElement rels = output.TryGetValue(relName, out var relBytes) ? XpsPackage.Xml(relBytes, _limits, cancellationToken) : new XElement(XpsPackage.Relationships + "Relationships");
            foreach (string resource in page.ResourceReferences(markup, name => {
                string resourceType = replacementTypes != null && replacementTypes.TryGetValue(name, out var replacementType) ? replacementType : (_types.TryGetValue(name, out var storedType) ? storedType : "");
                if (resourceType != XpsPackage.Type("resourcedictionary") || !output.TryGetValue(name, out var dictionaryBytes)) return null;
                if (dictionaryReferences.TryGetValue(name, out IReadOnlyList<string>? cached)) return cached;
                IReadOnlyList<string> references = XpsResourceSyntax.References(XpsPackage.Xml(dictionaryBytes, _limits, cancellationToken))
                    .Select(uri => XpsPackage.Resolve(name, uri)).ToArray();
                dictionaryReferences.Add(name, references);
                return references;
            })) {
                if (++resourceReferences > 1_000_000) throw new InvalidDataException("XPS output resource reference budget exceeded.");
                if (validateResources && !output.ContainsKey(resource)) throw new InvalidDataException("Missing XPS part: " + resource);
                string type = XpsPackage.Namespace(Format) + "/required-resource";
                if (!rels.Elements().Any(r => (string?)r.Attribute("Type") == type && XpsPackage.Resolve(page.PartName, (string?)r.Attribute("Target") ?? "") == resource))
                    rels.Add(new XElement(XpsPackage.Relationships + "Relationship", new XAttribute("Id", NextRelationshipId(rels)), new XAttribute("Type", type), new XAttribute("Target", "/" + resource)));
            }
            if (rels.HasElements) output[relName] = XpsPackage.Serialize(rels);
        }
        var types = new XElement(XpsPackage.ContentTypes + "Types", new XElement(XpsPackage.ContentTypes + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")));
        foreach (string name in output.Keys.Where(n => n != "[Content_Types].xml" && !n.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)).OrderBy(n => n, StringComparer.Ordinal))
            types.Add(new XElement(XpsPackage.ContentTypes + "Override", new XAttribute("PartName", "/" + name), new XAttribute("ContentType", replacementTypes != null && replacementTypes.TryGetValue(name, out var type) ? type : ContentType(name))));
        output["[Content_Types].xml"] = XpsPackage.Serialize(types);
        if (output.Count > _limits.MaxParts) throw Limit(nameof(XpsReadLimits.MaxParts), _limits.MaxParts, output.Count, "XPS output limits exceeded.");
        if (output.Values.Any(b => b.Length > _limits.MaxPartBytes)) throw Limit(nameof(XpsReadLimits.MaxPartBytes), _limits.MaxPartBytes, null, "XPS output limits exceeded.");
        if (output.Values.Sum(b => (long)b.Length) > _limits.MaxExpandedBytes) throw Limit(nameof(XpsReadLimits.MaxExpandedBytes), _limits.MaxExpandedBytes, null, "XPS output limits exceeded.");
        return output;
    }
    private static string NextRelationshipId(XElement relationships) {
        var ids = new HashSet<string>(relationships.Elements().Select(r => (string?)r.Attribute("Id") ?? ""), StringComparer.Ordinal);
        int index = 1;
        while (ids.Contains("rResource" + index.ToString(CultureInfo.InvariantCulture))) index++;
        return "rResource" + index.ToString(CultureInfo.InvariantCulture);
    }

}

internal static class XpsFontEncoding {
    internal static void Toggle(byte[] bytes, string name) {
        if (bytes.Length < 32 || !Guid.TryParse(Path.GetFileNameWithoutExtension(name), out var guid)) throw new InvalidDataException("Invalid obfuscated XPS font name or payload.");
        // ECMA-388 9.1.7.3: textual GUID octets in reverse order (not Guid.ToByteArray order).
        string hex = guid.ToString("N");
        for (int i = 0; i < 32; i++) bytes[i] ^= byte.Parse(hex.Substring((15 - i % 16) * 2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
    }
}
