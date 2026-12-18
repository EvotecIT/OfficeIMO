using OfficeIMO.Core.Internal;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.OpenDocument;

/// <summary>Native OpenDocument Spreadsheet document.</summary>
public sealed partial class OdsDocument : OdfDocument {
    internal OdsDocument(OdfPackage package, string? sourcePath) : base(package, sourcePath) {
        if (package.Kind != OdfDocumentKind.Spreadsheet) throw new InvalidDataException("Package is not an OpenDocument Spreadsheet document.");
    }

    /// <summary>Creates an empty ODF 1.4 spreadsheet.</summary>
    /// <param name="options">Creation settings, or <see langword="null"/> for ODF 1.4.</param>
    public static OdsDocument Create(OdfCreateOptions? options = null) => new OdsDocument(OdfPackage.Create(OdfDocumentKind.Spreadsheet, (options ?? new OdfCreateOptions()).Version), null);

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for ODF 1.4.</param>
    public static OdsDocument Create(System.IO.Stream stream, OdfCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates an empty ODF 1.4 spreadsheet associated with a path, without writing the file. A flat XML extension saves flat XML.</summary>
    /// <param name="path">The file that saving writes; a flat XML extension saves flat XML.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for ODF 1.4.</param>
    public static OdsDocument Create(string path, OdfCreateOptions? options = null) => (OdsDocument)OdfDocument.CreateAt(path, OdfDocumentKind.Spreadsheet, options);

    /// <summary>Loads an ODS package or flat .fods document from a path.</summary>
    public new static OdsDocument Load(string path, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OpenDocument, options?.OnReport, () => {
        OdfPackage package = OdfPackage.Load(path, options, out string fullPath, cancellationToken);
        return new OdsDocument(package, fullPath);
    }, LoadDiagnostics);

    /// <summary>Loads an ODS package or flat ODS XML from a stream.</summary>
    public new static OdsDocument Load(Stream stream, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OpenDocument, options?.OnReport, () => new OdsDocument(OdfPackage.Load(stream, options, cancellationToken), null), LoadDiagnostics);

    /// <summary>Asynchronously loads an ODS document from a path.</summary>
    public new static Task<OdsDocument> LoadAsync(string path, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.OpenDocument, options?.OnReport, async () => {
        OdfDocument document = await LoadPathAsync(path, options, cancellationToken).ConfigureAwait(false);
        return document as OdsDocument ?? throw new InvalidDataException("Package is not an OpenDocument Spreadsheet document.");
    }, LoadDiagnostics);

    /// <summary>Asynchronously loads an ODS document from a caller-owned stream.</summary>
    public new static Task<OdsDocument> LoadAsync(Stream stream, OdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.OpenDocument, options?.OnReport, async () => {
        OdfPackage package = await LoadPackageAsync(stream, options, cancellationToken).ConfigureAwait(false);
        return new OdsDocument(package, null);
    }, LoadDiagnostics);

    internal XElement SpreadsheetBody => GetBody(OdfNamespaces.Office + "spreadsheet");

    /// <summary>Worksheets in document order.</summary>
    public IReadOnlyList<OdsSheet> Sheets => SpreadsheetBody.Elements(OdfNamespaces.Table + "table")
        .Select(element => new OdsSheet(this, element)).ToList();

    /// <summary>Named ranges stored at workbook scope.</summary>
    public IReadOnlyList<OdsNamedRange> NamedRanges => GetNamedExpressions(create: false)?
        .Elements(OdfNamespaces.Table + "named-range")
        .Select(element => new OdsNamedRange(this, element)).ToList() ?? (IReadOnlyList<OdsNamedRange>)Array.Empty<OdsNamedRange>();

    /// <summary>Content validation rules stored at workbook scope.</summary>
    public IReadOnlyList<OdsValidation> Validations => SpreadsheetBody.Element(OdfNamespaces.Table + "content-validations")?
        .Elements(OdfNamespaces.Table + "content-validation")
        .Select(element => new OdsValidation(this, element)).ToList() ?? (IReadOnlyList<OdsValidation>)Array.Empty<OdsValidation>();

    /// <summary>Adds an empty worksheet.</summary>
    public OdsSheet AddSheet(string name) {
        ValidateSheetName(name);
        if (Sheets.Any(sheet => string.Equals(sheet.Name, name, StringComparison.Ordinal))) {
            throw new InvalidOperationException($"A worksheet named '{name}' already exists.");
        }
        var element = new XElement(OdfNamespaces.Table + "table",
            new XAttribute(OdfNamespaces.Table + "name", name),
            new XElement(OdfNamespaces.Table + "table-column"),
            new XElement(OdfNamespaces.Table + "table-row", new XElement(OdfNamespaces.Table + "table-cell")));
        InsertSpreadsheetMetadata(element, OdfNamespaces.Table + "named-expressions",
            OdfNamespaces.Table + "database-ranges", OdfNamespaces.Table + "data-pilot-tables",
            OdfNamespaces.Table + "consolidation", OdfNamespaces.Table + "dde-links");
        MarkPartDirty("content.xml");
        return new OdsSheet(this, element);
    }

    /// <summary>Finds a worksheet by its case-sensitive name.</summary>
    public OdsSheet? GetSheet(string name) => Sheets.FirstOrDefault(sheet => string.Equals(sheet.Name, name, StringComparison.Ordinal));

    /// <summary>Moves a worksheet to a zero-based position.</summary>
    public void MoveSheet(string name, int newIndex) {
        OdsSheet sheet = GetSheet(name) ?? throw new ArgumentException($"Worksheet '{name}' does not exist.", nameof(name));
        List<XElement> elements = SpreadsheetBody.Elements(OdfNamespaces.Table + "table").ToList();
        ArgumentOutOfRangeException.ThrowIfNegative(newIndex);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(newIndex, elements.Count);
        XElement moving = sheet.Element;
        moving.Remove();
        elements.Remove(moving);
        if (newIndex >= elements.Count) InsertSpreadsheetMetadata(moving,
            OdfNamespaces.Table + "named-expressions", OdfNamespaces.Table + "database-ranges",
            OdfNamespaces.Table + "data-pilot-tables", OdfNamespaces.Table + "consolidation",
            OdfNamespaces.Table + "dde-links");
        else elements[newIndex].AddBeforeSelf(moving);
        MarkPartDirty("content.xml");
    }

    /// <summary>Removes a worksheet.</summary>
    public bool RemoveSheet(string name) {
        OdsSheet? sheet = GetSheet(name);
        if (sheet == null) return false;
        sheet.Element.Remove();
        MarkPartDirty("content.xml");
        return true;
    }

    /// <summary>Adds a workbook-scoped named range using ODF address syntax.</summary>
    public OdsNamedRange AddNamedRange(string name, string cellRangeAddress, string? baseCellAddress = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentException.ThrowIfNullOrWhiteSpace(cellRangeAddress);
        if (!SpreadsheetRangeReference.TryParse(cellRangeAddress, SpreadsheetAddressDialect.OpenDocument,
                out SpreadsheetRangeReference? range)) {
            throw new ArgumentException("Cell range address must use valid OpenDocument address syntax.", nameof(cellRangeAddress));
        }
        string effectiveBaseCellAddress;
        if (baseCellAddress == null) {
            if (!range!.Start.IsCell) {
                throw new ArgumentException("A whole-row or whole-column named range requires an explicit base cell address.", nameof(baseCellAddress));
            }
            effectiveBaseCellAddress = range.FormatBaseCell(SpreadsheetAddressDialect.OpenDocument);
        } else {
            if (!SpreadsheetRangeReference.TryParse(baseCellAddress, SpreadsheetAddressDialect.OpenDocument,
                    out SpreadsheetRangeReference? parsedBase) || parsedBase!.IsRange || !parsedBase.Start.IsCell) {
                throw new ArgumentException("Base cell address must identify one OpenDocument cell.", nameof(baseCellAddress));
            }
            effectiveBaseCellAddress = parsedBase.FormatBaseCell(SpreadsheetAddressDialect.OpenDocument);
        }
        XElement container = GetNamedExpressions(create: true)!;
        if (container.Elements(OdfNamespaces.Table + "named-range").Any(element =>
                string.Equals((string?)element.Attribute(OdfNamespaces.Table + "name"), name, StringComparison.Ordinal))) {
            throw new InvalidOperationException($"A named range called '{name}' already exists.");
        }
        var element = new XElement(OdfNamespaces.Table + "named-range",
            new XAttribute(OdfNamespaces.Table + "name", name),
            new XAttribute(OdfNamespaces.Table + "cell-range-address", cellRangeAddress),
            new XAttribute(OdfNamespaces.Table + "base-cell-address", effectiveBaseCellAddress));
        container.Add(element);
        MarkPartDirty("content.xml");
        return new OdsNamedRange(this, element);
    }

    /// <summary>Adds a validation rule with a preserved ODF condition expression.</summary>
    public OdsValidation AddValidation(string name, string condition, bool allowEmptyCell = true) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentException.ThrowIfNullOrWhiteSpace(condition);
        XElement? container = SpreadsheetBody.Element(OdfNamespaces.Table + "content-validations");
        if (container == null) {
            container = new XElement(OdfNamespaces.Table + "content-validations");
            SpreadsheetBody.AddFirst(container);
        }
        var element = new XElement(OdfNamespaces.Table + "content-validation",
            new XAttribute(OdfNamespaces.Table + "name", name),
            new XAttribute(OdfNamespaces.Table + "condition", condition),
            new XAttribute(OdfNamespaces.Table + "allow-empty-cell", allowEmptyCell ? "true" : "false"));
        container.Add(element);
        MarkPartDirty("content.xml");
        return new OdsValidation(this, element);
    }

    /// <summary>Adds a validation rule from typed interoperable condition syntax.</summary>
    public OdsValidation AddValidation(string name, OdsValidationConditionSyntax condition, bool allowEmptyCell = true) {
        ArgumentNullException.ThrowIfNull(condition);
        return AddValidation(name, condition.ToString(), allowEmptyCell);
    }

    private XElement? GetNamedExpressions(bool create) {
        XElement? element = SpreadsheetBody.Element(OdfNamespaces.Table + "named-expressions");
        if (element == null && create) {
            element = new XElement(OdfNamespaces.Table + "named-expressions");
            InsertSpreadsheetMetadata(element, OdfNamespaces.Table + "database-ranges",
                OdfNamespaces.Table + "data-pilot-tables",
                OdfNamespaces.Table + "consolidation", OdfNamespaces.Table + "dde-links");
            MarkPartDirty("content.xml");
        }
        return element;
    }

    private void InsertSpreadsheetMetadata(XElement element, params XName[] laterElements) {
        XElement? next = SpreadsheetBody.Elements().FirstOrDefault(child => laterElements.Contains(child.Name));
        if (next == null) SpreadsheetBody.Add(element);
        else next.AddBeforeSelf(element);
    }

    private static void ValidateSheetName(string name) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
    }
}
