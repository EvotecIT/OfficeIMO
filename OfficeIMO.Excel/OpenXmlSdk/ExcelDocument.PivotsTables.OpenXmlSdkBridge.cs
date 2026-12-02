using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.OpenXml {
    internal readonly partial struct ExcelPartRef {
        /// <summary>The workbook part of the opened package, or none when the package has no workbook part.</summary>
        internal static ExcelPartRef WorkbookIfPresent(ExcelDocument document) => FromSdk(document._spreadSheetDocument);

        /// <summary>The package that holds the part, as an identity, or null.</summary>
        internal object? PackageIdentity => _part?.OpenXmlPackage;

        /// <summary>The package's character limit for one part; 0 means no limit.</summary>
        internal long MaxCharactersInPart => _part?.OpenXmlPackage.MaxCharactersInPart ?? 0;

        /// <summary>Adds the workbook's styles part, related under a new or given id.</summary>
        internal ExcelPartRef AddWorkbookStylesPart(string? id = null) {
            if (_part == null) throw new InvalidOperationException("There is no part to add a part to.");
            return new ExcelPartRef(id == null ? _part.AddNewPart<WorkbookStylesPart>() : _part.AddNewPart<WorkbookStylesPart>(id));
        }
    }
}

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Replaces the worksheet with an empty one that has the default sheet view.</summary>
        internal void ResetToDefaultWorksheet() => ResetWorksheet(new Worksheet(CreateDefaultSheetViews(), new SheetData()));
    }

    public partial class ExcelDocument {
        /// <summary>The package part of a pivot table, or none.</summary>
        private ExcelPartRef FindPivotTablePartRef(ExcelPivotTableInfo pivot) => ExcelPartRef.FromSdk(FindPivotTablePart(pivot));

        /// <summary>The workbook part the document was bound to, without opening or flushing the package.</summary>
        private ExcelPartRef BoundWorkbookPart => ExcelPartRef.FromSdk(_workBookPartValue);

        /// <summary>The workbook part the styles state was last read through, without opening or flushing the package.</summary>
        private ExcelPartRef BoundWorkbookPartForStyles => ExcelPartRef.FromSdk(_knownWorkbookPart ?? _workBookPartValue);

        private static ExcelStylesheet? ReadAttachedStyles(WorkbookPart workbook, CancellationToken cancellationToken = default) =>
            ReadAttachedStyles(ExcelPartRef.FromSdk(workbook), cancellationToken);

        /// <summary>Records that callers hold the SDK package, so its loaded stylesheet root can carry their edits.</summary>
        private static void MarkPackageExposed(OpenXmlPackage package) =>
            WorkbookStylesState.ExposedPackages.GetValue(package, static _ => new object());

        /// <summary>Creates the SpreadsheetML worksheet child with this name, read with its content from <paramref name="xml"/>.</summary>
        private static OfficeXmlNode CreateWorksheetMetadataElement(string localName, string xml) => OfficeXmlNode.FromSdk(localName switch {
            "sheetPr" => new SheetProperties(xml),
            "sheetViews" => new SheetViews(xml),
            "autoFilter" => new AutoFilter(xml),
            "conditionalFormatting" => new ConditionalFormatting(xml),
            "dataValidations" => new DataValidations(xml),
            "headerFooter" => new HeaderFooter(xml),
            "rowBreaks" => new RowBreaks(xml),
            "colBreaks" => new ColumnBreaks(xml),
            "cellWatches" => new CellWatches(xml),
            "ignoredErrors" => new IgnoredErrors(xml),
            _ => throw new ArgumentOutOfRangeException(nameof(localName), localName, "The worksheet child is not read from markup here.")
        });

        /// <summary>Sets an attribute under the prefix it was read with.</summary>
        private static void SetMarkupAttribute(OfficeXmlNode element, string prefix, string localName, string namespaceUri, string value) =>
            ((OpenXmlElement)element.SdkElement!).SetAttribute(new OpenXmlAttribute(prefix, localName, namespaceUri, value));

        // A package handed to callers through the SDK keeps its loaded stylesheet DOM: callers may hold references to its
        // elements, so new style markup is merged into that DOM instead of replacing it.

        /// <summary>Brings the loaded SDK stylesheet root in line with <paramref name="bytes"/> and returns it.</summary>
        private static OfficeXmlNode ReconcileBorrowedStylesheet(ExcelPartRef part, byte[] bytes) =>
            OfficeXmlNode.FromSdk(ReconcileBorrowedStylesheet((WorkbookStylesPart)part.SdkPart!, bytes));

        private static Stylesheet ReconcileBorrowedStylesheet(WorkbookStylesPart part, byte[] bytes) {
            var replacement = new Stylesheet(ReadStylesheetRoot(bytes));
            if (part.Stylesheet is not Stylesheet loaded) {
                part.Stylesheet = replacement;
                return replacement;
            }
            // Callers may hold references to elements that have not changed.
            SynchronizeStyleChildren(loaded, replacement);
            return loaded;
        }

        private static void SynchronizeStyleChildren(OpenXmlCompositeElement current, OpenXmlCompositeElement replacement) {
            bool indexed = IsStyleCollection(current) && current.LocalName != "cellStyles";
            OpenXmlElement[] original = current.ChildElements.ToArray();
            OpenXmlElement[] updated = replacement.ChildElements.ToArray();
            var retained = new HashSet<OpenXmlElement>();
            OpenXmlElement? cursor = current.FirstChild;
            for (int index = 0; index < updated.Length; index++) {
                OpenXmlElement desired = updated[index];
                OpenXmlElement? previous = null;
                if (indexed) {
                    // Equal XML can occur at multiple indices. Reuse a format only at its original slot.
                    if (index < original.Length && SameElementName(original[index], desired)) previous = original[index];
                } else if (NamedStyleName(desired) is string name) {
                    previous = original.FirstOrDefault(child => !retained.Contains(child)
                        && string.Equals(NamedStyleName(child), name, StringComparison.OrdinalIgnoreCase));
                } else {
                    string markup = desired.OuterXml;
                    previous = original.FirstOrDefault(child => !retained.Contains(child) && SameElementName(child, desired)
                        && child.OuterXml == markup);
                    if (previous == null && CanSynchronizeStyleChildren(desired)) {
                        previous = original.FirstOrDefault(child => !retained.Contains(child) && SameElementName(child, desired));
                    }
                }

                OpenXmlElement next = desired;
                if (previous != null && previous.OuterXml == desired.OuterXml) {
                    next = previous;
                } else if (previous != null && NamedStyleName(desired) != null) {
                    // The name identifies a catalog entry even when a redefinition changes its attributes.
                    SynchronizeStyleAttributes(previous, desired);
                    next = previous;
                } else if (previous is OpenXmlCompositeElement composite && desired is OpenXmlCompositeElement updatedComposite
                    && CanSynchronizeStyleChildren(desired)) {
                    next = composite;
                    foreach (OpenXmlAttribute attribute in desired.GetAttributes()) composite.SetAttribute(attribute);
                    SynchronizeStyleChildren(composite, updatedComposite);
                }

                retained.Add(next);
                if (ReferenceEquals(next, cursor)) {
                    cursor = next.NextSibling();
                } else {
                    next.Remove();
                    current.InsertBefore(next, cursor);
                }
            }
            foreach (OpenXmlElement child in current.ChildElements.ToArray()) {
                if (!retained.Contains(child)) child.Remove();
            }
        }

        private static string? NamedStyleName(OpenXmlElement element) =>
            element.LocalName == "cellStyle" && element.NamespaceUri == SpreadsheetXmlContent.SpreadsheetNamespace
                ? OfficeXmlNode.FromSdk(element).Attribute("name") : null;

        private static void SynchronizeStyleAttributes(OpenXmlElement current, OpenXmlElement replacement) {
            var attributes = replacement.GetAttributes();
            foreach (OpenXmlAttribute attribute in current.GetAttributes()) {
                if (!attributes.Any(desired => desired.LocalName == attribute.LocalName && desired.NamespaceUri == attribute.NamespaceUri))
                    current.RemoveAttribute(attribute.LocalName, attribute.NamespaceUri);
            }
            foreach (OpenXmlAttribute attribute in attributes) current.SetAttribute(attribute);
        }

        private static bool SameElementName(OpenXmlElement first, OpenXmlElement second) =>
            first.LocalName == second.LocalName && first.NamespaceUri == second.NamespaceUri;

        private static bool CanSynchronizeStyleChildren(OpenXmlElement element) =>
            IsStyleCollection(element) || element is AlternateContent or AlternateContentChoice or AlternateContentFallback;

        private static bool IsStyleCollection(OpenXmlElement element) =>
            element.NamespaceUri == SpreadsheetXmlContent.SpreadsheetNamespace && element.LocalName is
                "numFmts" or "fonts" or "fills" or "borders" or "cellStyleXfs" or "cellXfs" or "cellStyles" or "dxfs" or "tableStyles";
    }
}
