using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel;

/// <summary>
/// Raw access to the parts of the workbook package: list them with their content types and relationships, read a part
/// as XML text or bytes, replace its content, add a new part related from another part or from the package, and remove
/// one. Part URIs are package-relative and start with a slash, for example <c>/xl/workbook.xml</c>.
/// </summary>
/// <remarks>
/// Parts the workbook model owns can be read but not replaced or removed here: the workbook, worksheets, chartsheets,
/// styles, shared strings, theme, calculation chain, tables, pivot tables and caches, drawings, charts, notes and
/// threaded comments, the VBA project, signatures and the document properties. Reading one returns its current content,
/// including edits not saved yet. Edit them through the workbook API instead.
/// </remarks>
public sealed class ExcelPackageParts {
    private readonly ExcelDocument _document;

    internal ExcelPackageParts(ExcelDocument document) => _document = document;

    /// <summary>Gets the URI of the workbook part.</summary>
    public string WorkbookUri => Execute(() => ExcelPartRef.Workbook(_document).Name);

    /// <summary>Gets the URI of a worksheet's part.</summary>
    /// <param name="sheet">A worksheet of this workbook.</param>
    public string GetWorksheetUri(ExcelSheet sheet) {
        ArgumentNullException.ThrowIfNull(sheet);
        if (!ReferenceEquals(sheet.Document, _document)) {
            throw new ArgumentException("The worksheet belongs to another workbook.", nameof(sheet));
        }
        return Execute(() => ExcelPartRef.WorksheetForMetadata(sheet).Name);
    }

    /// <summary>
    /// Lists every part of the package, relationship parts and the content-type catalog excepted. Each entry carries the
    /// first relationship that targets the part, or empty relationship values when nothing relates to it.
    /// </summary>
    public IReadOnlyList<ExcelPackagePartInfo> List() => Execute(() => {
        ExcelPackage package = _document.Package;
        var relationships = new Dictionary<string, ExcelRelationship>(StringComparer.OrdinalIgnoreCase);
        foreach (string? source in package.RelationshipSources()) {
            foreach (ExcelRelationship relationship in package.Relationships(source)) {
                if (!relationship.IsExternal && relationship.TargetPart is { } target && !relationships.ContainsKey(target)) {
                    relationships.Add(target, relationship);
                }
            }
        }

        var parts = new List<ExcelPackagePartInfo>();
        foreach (string name in package.Opc.PartNames) {
            if (IsPackageInfrastructure(name)) continue;
            ExcelPackagePart? part = package.Part(name);
            if (part == null) continue;
            string contentType = package.ContentTypeOf(part) ?? string.Empty;
            parts.Add(relationships.TryGetValue(name, out ExcelRelationship relationship)
                ? new ExcelPackagePartInfo(relationship.Id, part.Name, contentType, relationship.Type)
                : new ExcelPackagePartInfo(string.Empty, part.Name, contentType, string.Empty));
        }
        return (IReadOnlyList<ExcelPackagePartInfo>)parts.AsReadOnly();
    });

    /// <summary>Lists the parts a source part relates to, in relationship order. External targets are not listed.</summary>
    /// <param name="sourceUri">The relating part, or <see langword="null"/> for the package's own relationships.</param>
    public IReadOnlyList<ExcelPackagePartInfo> GetRelatedParts(string? sourceUri) => Execute(() => {
        ExcelPackage package = _document.Package;
        string? source = sourceUri == null ? null : RequirePart(package, sourceUri).Name;
        var parts = new List<ExcelPackagePartInfo>();
        foreach (ExcelRelationship relationship in package.Relationships(source)) {
            if (relationship.IsExternal || relationship.TargetPart is not { } target || package.Part(target) is not { } part) continue;
            parts.Add(new ExcelPackagePartInfo(relationship.Id, part.Name, package.ContentTypeOf(part) ?? string.Empty, relationship.Type));
        }
        return (IReadOnlyList<ExcelPackagePartInfo>)parts.AsReadOnly();
    });

    /// <summary>Returns whether the package has a part with this URI.</summary>
    public bool Contains(string uri) {
        ArgumentException.ThrowIfNullOrWhiteSpace(uri);
        return Execute(() => !IsPackageInfrastructure(Normalize(uri)) && _document.Package.Part(Normalize(uri)) != null);
    }

    /// <summary>Reads a part's content as bytes.</summary>
    /// <param name="uri">The part URI.</param>
    public byte[] ReadBytes(string uri) {
        ArgumentException.ThrowIfNullOrWhiteSpace(uri);
        (ExcelPartRef part, bool owned) = Execute(() => {
            ExcelPartRef found = new(RequirePart(_document.Package, uri));
            return (found, IsModelOwned(found));
        });
        // A part the workbook model owns may hold edits the model writes on save, so it is read from a current snapshot.
        return owned ? ReadFromSnapshot(part.Name) : Execute(() => part.ReadAllBytes());
    }

    /// <summary>Reads a part's content as XML text.</summary>
    /// <param name="uri">The part URI.</param>
    public string ReadXml(string uri) {
        byte[] bytes = ReadBytes(uri);
        using var reader = new StreamReader(new MemoryStream(bytes, writable: false), Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        return reader.ReadToEnd();
    }

    /// <summary>Replaces the content of a part with XML text.</summary>
    /// <param name="uri">The part URI.</param>
    /// <param name="xml">Well-formed XML.</param>
    /// <exception cref="InvalidOperationException">The workbook model owns the part, or the workbook is read-only.</exception>
    public void Replace(string uri, string xml) => Replace(uri, EncodeXml(xml));

    /// <summary>Replaces the content of a part with bytes.</summary>
    /// <param name="uri">The part URI.</param>
    /// <param name="content">The new content.</param>
    /// <exception cref="InvalidOperationException">The workbook model owns the part, or the workbook is read-only.</exception>
    public void Replace(string uri, byte[] content) {
        ArgumentException.ThrowIfNullOrWhiteSpace(uri);
        ArgumentNullException.ThrowIfNull(content);
        Execute(() => {
            ExcelPartRef part = new(RequirePart(_document.Package, uri));
            EnsureEditable(part);
            part.Feed((byte[])content.Clone());
            _document.MarkRawPartChanged();
        });
    }

    /// <summary>Adds a part with XML content and relates it from a source part or from the package.</summary>
    /// <param name="sourceUri">The relating part, such as <see cref="WorkbookUri"/> or a worksheet URI, or <see langword="null"/> for the package.</param>
    /// <param name="relationshipType">The relationship type that describes the part's role.</param>
    /// <param name="contentType">The part's content type.</param>
    /// <param name="xml">Well-formed XML.</param>
    /// <returns>The added part, named next to the source part, and the relationship from the source.</returns>
    public ExcelPackagePartInfo Add(string? sourceUri, string relationshipType, string contentType, string xml) =>
        Add(sourceUri, relationshipType, contentType, EncodeXml(xml));

    /// <summary>Adds a part with binary content and relates it from a source part or from the package.</summary>
    /// <param name="sourceUri">The relating part, such as <see cref="WorkbookUri"/> or a worksheet URI, or <see langword="null"/> for the package.</param>
    /// <param name="relationshipType">The relationship type that describes the part's role.</param>
    /// <param name="contentType">The part's content type.</param>
    /// <param name="content">The part's content.</param>
    /// <param name="uri">The new part's URI; when omitted, a name is chosen next to the source part.</param>
    /// <returns>The added part and the relationship from the source.</returns>
    public ExcelPackagePartInfo Add(string? sourceUri, string relationshipType, string contentType, byte[] content, string? uri = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(relationshipType);
        ArgumentException.ThrowIfNullOrWhiteSpace(contentType);
        ArgumentNullException.ThrowIfNull(content);
        return Execute(() => {
            ExcelPackage package = _document.Package;
            EnsureWritable(package);
            string? source = sourceUri == null ? null : RequirePart(package, sourceUri).Name;
            ExcelPackagePart added;
            if (uri == null) {
                string extension = contentType.EndsWith("xml", StringComparison.OrdinalIgnoreCase) ? "xml" : "bin";
                added = package.AddPart(source, ExcelPackagePartTypes.Get(ExcelPartKind.Extended), contentType, extension: extension,
                    relationshipType: relationshipType);
            } else {
                string name = Normalize(uri);
                if (!OfficeOpcPartNames.IsCanonicalPartPath(name) || IsPackageInfrastructure(name)) {
                    throw new ArgumentException("The part URI is not a valid part name.", nameof(uri));
                }
                if (package.Opc.PartExists(name)) throw new ArgumentException("The package already has a part named '" + name + "'.", nameof(uri));
                added = package.AddPartNamed(source, name, contentType, relationshipType, id: null, ExcelPartKind.Extended);
            }
            package.SetBytes(added, (byte[])content.Clone());
            _document.MarkRawPartChanged();
            ExcelRelationship relationship = package.Relationships(source)
                .Last(item => !item.IsExternal && string.Equals(item.TargetPart, added.Name, StringComparison.OrdinalIgnoreCase));
            return new ExcelPackagePartInfo(relationship.Id, added.Name, contentType, relationshipType);
        });
    }

    /// <summary>
    /// Removes a part, every relationship that targets it and the parts only it related to.
    /// </summary>
    /// <param name="uri">The part URI.</param>
    /// <exception cref="InvalidOperationException">
    /// The workbook model owns the part, a relating part's markup refers to the relationship, or the workbook is read-only.
    /// </exception>
    public void Remove(string uri) {
        ArgumentException.ThrowIfNullOrWhiteSpace(uri);
        Execute(() => {
            ExcelPackage package = _document.Package;
            ExcelPartRef part = new(RequirePart(package, uri));
            EnsureEditable(part);
            foreach (string? source in package.RelationshipSources().ToList()) {
                if (source == null) continue;
                foreach (ExcelRelationship relationship in package.Relationships(source)) {
                    if (relationship.IsExternal || !string.Equals(relationship.TargetPart, part.Name, StringComparison.OrdinalIgnoreCase)) continue;
                    if (MarkupRefersTo(package, source, relationship.Id)) {
                        throw new InvalidOperationException("The part '" + source + "' refers to '" + part.Name + "' through relationship '"
                            + relationship.Id + "'. Remove the reference through the workbook API first.");
                    }
                }
            }
            package.DeletePart(part.PackagePart!);
            _document.MarkRawPartChanged();
        });
    }

    private T Execute<T>(Func<T> action) => Locking.ExecuteWrite(_document.EnsureLock(), action);

    private void Execute(Action action) => Locking.ExecuteWrite(_document.EnsureLock(), action);

    private byte[] ReadFromSnapshot(string partName) {
        using Stream snapshot = _document.CapturePackageSnapshot();
        using var archive = new ZipArchive(snapshot, ZipArchiveMode.Read, leaveOpen: true);
        string entryName = partName.TrimStart('/');
        ZipArchiveEntry entry = archive.Entries.FirstOrDefault(item => string.Equals(item.FullName, entryName, StringComparison.OrdinalIgnoreCase))
            ?? throw new InvalidOperationException("The part '" + partName + "' is not in the saved workbook.");
        using Stream content = entry.Open();
        using var buffer = new MemoryStream();
        content.CopyTo(buffer);
        return buffer.ToArray();
    }

    private static bool MarkupRefersTo(ExcelPackage package, string source, string relationshipId) {
        ExcelPackagePart? part = package.Part(source);
        if (part == null || package.Tree(part) is not { } tree) return false;
        byte[] bytes = tree.WriteFragment(tree.Root);
        using var reader = XmlReader.Create(new MemoryStream(bytes, writable: false),
            new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
        while (reader.Read()) {
            if (reader.NodeType != XmlNodeType.Element || !reader.MoveToFirstAttribute()) continue;
            do {
                if (string.Equals(reader.Value, relationshipId, StringComparison.Ordinal)
                    && OfficeXmlNamespaces.TryGetKnownId(reader.NamespaceURI, out int id)
                    && id == OfficeXmlNamespaces.Relationships) {
                    return true;
                }
            } while (reader.MoveToNextAttribute());
        }
        return false;
    }

    private static ExcelPackagePart RequirePart(ExcelPackage package, string uri) {
        string name = Normalize(uri);
        if (IsPackageInfrastructure(name)) {
            throw new ArgumentException("Relationship parts and the content-type catalog are edited through Add and Remove.", nameof(uri));
        }
        ExcelPackagePart part = package.Part(name) ?? throw new ArgumentException("The package has no part named '" + name + "'.", nameof(uri));
        if (part.RelationshipType == null) {
            foreach (string? source in package.RelationshipSources()) {
                foreach ((string _, ExcelPackagePart related) in package.RelatedParts(source, ExcelPartKind.Other)) {
                    if (ReferenceEquals(related, part) && part.RelationshipType != null) return part;
                }
            }
        }
        return part;
    }

    private void EnsureEditable(ExcelPartRef part) {
        EnsureWritable(part.Package!);
        if (IsModelOwned(part)) {
            throw new InvalidOperationException("The workbook model owns the part '" + part.Name + "' (" + part.Kind
                + "). Edit it through the workbook API; only parts the model does not own can be replaced or removed.");
        }
    }

    private void EnsureWritable(ExcelPackage package) {
        if (package.IsReadOnly || _document.FileOpenAccess == FileAccess.Read) {
            throw new InvalidOperationException("The workbook is read-only.");
        }
    }

    private static bool IsModelOwned(ExcelPartRef part) => part.Kind switch {
        ExcelPartKind.Workbook or ExcelPartKind.Worksheet or ExcelPartKind.Chartsheet or ExcelPartKind.DialogSheet
            or ExcelPartKind.MacroSheet or ExcelPartKind.InternationalMacroSheet or ExcelPartKind.WorkbookStyles
            or ExcelPartKind.SharedStrings or ExcelPartKind.Theme or ExcelPartKind.CalculationChain or ExcelPartKind.Table
            or ExcelPartKind.Pivot or ExcelPartKind.PivotCacheDefinition or ExcelPartKind.PivotCacheRecords
            or ExcelPartKind.Drawings or ExcelPartKind.Chart or ExcelPartKind.VmlDrawing or ExcelPartKind.WorksheetComments
            or ExcelPartKind.ThreadedComments or ExcelPartKind.WorkbookPeople or ExcelPartKind.CellMetadata
            or ExcelPartKind.VbaProject or ExcelPartKind.DigitalSignatureOrigin or ExcelPartKind.DigitalSignature
            or ExcelPartKind.CoreProperties or ExcelPartKind.ApplicationProperties or ExcelPartKind.CustomProperties => true,
        _ => false
    };

    private static bool IsPackageInfrastructure(string name) =>
        string.Equals(name, OfficeOpcEditablePackage.ContentTypesPartName, StringComparison.OrdinalIgnoreCase)
        || OfficeOpcPartNames.GetRelationshipSourceDirectory(name) != null;

    private static string Normalize(string uri) {
        string name = uri.Trim().Replace('\\', '/');
        return name.StartsWith("/", StringComparison.Ordinal) ? name : "/" + name;
    }

    private static byte[] EncodeXml(string xml) {
        ArgumentException.ThrowIfNullOrWhiteSpace(xml);
        using (var reader = XmlReader.Create(new StringReader(xml), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null })) {
            try {
                while (reader.Read()) { }
            } catch (XmlException exception) {
                throw new ArgumentException("The part content is not well-formed XML: " + exception.Message, nameof(xml), exception);
            }
        }
        return new UTF8Encoding(false).GetBytes(WithUtf8Declaration(xml));
    }

    // The part is written as UTF-8, so a declaration naming another encoding (XmlSerializer through a StringWriter
    // declares utf-16) would make the saved bytes unreadable. Rewrite its encoding; keep version and standalone.
    private static string WithUtf8Declaration(string xml) {
        string text = xml.TrimStart('\uFEFF');
        if (!text.StartsWith("<?xml", StringComparison.Ordinal)) return text;
        int end = text.IndexOf("?>", StringComparison.Ordinal);
        if (end < 0) return text;
        string declaration = text.Substring(0, end);
        string rewritten = Regex.Replace(declaration, @"\sencoding\s*=\s*(""[^""]*""|'[^']*')", " encoding=\"UTF-8\"");
        return rewritten + text.Substring(end);
    }
}
