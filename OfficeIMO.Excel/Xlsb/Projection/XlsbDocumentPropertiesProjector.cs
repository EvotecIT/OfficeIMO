using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Projection;

/// <summary>Projects an XLSB package's core, extended and custom document properties into the editable workbook.</summary>
internal static partial class XlsbDocumentPropertiesProjector {
    private const string CoreNamespace = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
    private const string DublinCoreNamespace = "http://purl.org/dc/elements/1.1/";
    private const string DublinCoreTermsNamespace = "http://purl.org/dc/terms/";
    private const string ExtendedNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
    private const string CustomNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";

    internal static void Apply(ExcelDocument document, XlsbWorkbook workbook) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(workbook);
        if (workbook.CorePropertiesXml != null) {
            if (TryLoadRoot(workbook.CorePropertiesXml, CoreNamespace, "coreProperties", out XElement? core)) {
                ApplyCore(document, core!);
            } else {
                Skip(workbook, "core");
            }
        }

        if (workbook.ExtendedPropertiesXml != null) {
            bool installed = TryLoadRoot(workbook.ExtendedPropertiesXml, ExtendedNamespace, "Properties", out _)
                && TryInstall(document, document.GetOrAddMaterializedPropertiesPart(ExcelPartKind.ApplicationProperties),
                    workbook.ExtendedPropertiesXml, part => { _ = part.Root; });
            if (!installed) Skip(workbook, "extended");
        }

        if (workbook.CustomPropertiesXml != null) {
            bool installed = TryLoadRoot(workbook.CustomPropertiesXml, CustomNamespace, "Properties", out _)
                && TryInstall(document, document.GetOrAddMaterializedPropertiesPart(ExcelPartKind.CustomProperties),
                    workbook.CustomPropertiesXml, part => {
                        _ = part.Root;
                        document.LoadCustomDocumentProperties();
                    });
            if (!installed) {
                document.LoadCustomDocumentProperties();
                Skip(workbook, "custom");
            }
        }
    }

    // Installs the part and loads its root once, so a part the package cannot read is removed
    // here instead of failing a later property read or save.
    private static bool TryInstall(ExcelDocument document, ExcelPartRef part, byte[] bytes, Action<ExcelPartRef> verify) {
        try {
            using (var input = new MemoryStream(bytes, writable: false)) part.Feed(input);
            verify(part);
            return true;
        } catch (Exception exception) when (exception is InvalidDataException or XmlException
            or InvalidOperationException or FormatException || ExcelDocument.IsMaterializedPackageException(exception)) {
            document.DeleteMaterializedPropertiesPart(part);
            return false;
        }
    }

    private static void Skip(XlsbWorkbook workbook, string kind) =>
        XlsbWorkbookReader.AddDocumentPropertiesSkipped(workbook, null,
            $"The {kind} document-property part is not well-formed property XML and was not imported.");

    private static void ApplyCore(ExcelDocument document, XElement root) {
        foreach (XElement element in root.Elements()) {
            string value = element.Value;
            string name = element.Name.LocalName;
            switch (element.Name.NamespaceName) {
                case DublinCoreNamespace:
                    if (name is "title" or "subject" or "creator" or "description" or "identifier" or "language") {
                        document.SetMaterializedCoreProperty(name, value);
                    }
                    break;
                case CoreNamespace:
                    if (name is "keywords" or "lastModifiedBy" or "revision" or "category" or "version" or "contentStatus") {
                        document.SetMaterializedCoreProperty(name, value);
                    } else if (name == "lastPrinted") {
                        document.SetMaterializedCoreDate(name, ParseDate(value));
                    }
                    break;
                case DublinCoreTermsNamespace:
                    if (name is "created" or "modified") document.SetMaterializedCoreDate(name, ParseDate(value));
                    break;
            }
        }
    }

    private static DateTime? ParseDate(string value) {
        return DateTime.TryParse(value.Trim(), CultureInfo.InvariantCulture,
            DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out DateTime parsed)
            ? DateTime.SpecifyKind(parsed, DateTimeKind.Utc)
            : null;
    }

    private static bool TryLoadRoot(byte[] bytes, string namespaceName, string localName, out XElement? root) {
        root = null;
        try {
            using var stream = new MemoryStream(bytes, writable: false);
            using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null
            });
            root = XDocument.Load(reader, LoadOptions.None).Root;
        } catch (XmlException) {
            // Malformed optional metadata stays out of the model and must not prevent loading.
            return false;
        }
        return root != null && root.Name == XName.Get(localName, namespaceName);
    }
}
