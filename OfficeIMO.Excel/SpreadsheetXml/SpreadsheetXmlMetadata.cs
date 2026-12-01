using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.SpreadsheetXml.SpreadsheetXmlContext;

namespace OfficeIMO.Excel.SpreadsheetXml;

internal static class SpreadsheetXmlMetadata {
    private const int Ns = OfficeXmlNamespaces.SpreadsheetML;
    private const string HyperlinkRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "hyperlink";
    internal static void ReadCell(XElement source, ExcelSheet sheet, int row, int column, SpreadsheetXmlContext context) {
        string reference = ExcelA1.CellReference(row, column);
        if ((string?)source.Attribute(Ss + "HRef") is string link) {
            string? tooltip = (string?)source.Attribute(X + "HRefScreenTip");
            if (link.StartsWith("#", StringComparison.Ordinal)) sheet.AddInternalHyperlinkReference(reference, link.Substring(1), style: false, normalizeLocation: false, tooltip: tooltip);
            else sheet.SetHyperlinkReference(row, column, link, style: false, tooltip: tooltip);
        }
        XElement[] comments = source.Elements(Ss + "Comment").ToArray();
        if (comments.Length > 1) throw new InvalidDataException("Multiple comments on an XML Spreadsheet cell.");
        if (comments.Length == 0) return;
        XElement comment = comments[0];
        context.Inspect(comment, new[] { "Data" }, new[] { "Author", "ShowAlways" });
        XElement? data = comment.Element(Ss + "Data");
        string text = data?.Value ?? string.Empty;
        if (text.Length > 32767) throw new InvalidDataException("XML Spreadsheet comment exceeds the text limit.");

        if ((string?)comment.Attribute(Ss + "ShowAlways") == "1") context.Omitted("comment visibility");
        if (text.Length > 0) {
            string author = (string?)comment.Attribute(Ss + "Author") ?? string.Empty;
            if (data?.HasElements == true) sheet.SetCommentRichText(row, column, SpreadsheetXmlRichText.Read(data, context), author);
            else sheet.SetComment(row, column, text, author);
        }
    }

    internal static void ReadNames(XElement? source, object workbookPart, uint? scope, SpreadsheetXmlContext context) {
        if (source == null) return;
        context.Inspect(source, new[] { "NamedRange" }, Array.Empty<string>());
        OfficeXmlNode names = ExcelDocument.GetOrCreateDefinedNameList(ExcelPartRef.FromSdk(workbookPart).Root);
        foreach (XElement element in source.Elements(Ss + "NamedRange")) {
            context.Options.CancellationToken.ThrowIfCancellationRequested();
            context.Inspect(element, Array.Empty<string>(), new[] { "Name", "RefersTo", "Hidden" });
            string name = (string?)element.Attribute(Ss + "Name") ?? throw new InvalidDataException("Missing defined name.");
            name = name is "Print_Area" or "Print_Titles" or "_FilterDatabase" ? "_xlnm." + name : ExcelDocument.NormalizeDefinedName(name, ExcelDefinedNameValidationMode.Strict);
            context.DefinedName(name, scope);
            string formula = (string?)element.Attribute(Ss + "RefersTo") ?? throw new InvalidDataException("Missing defined-name reference.");
            if (formula.Length > 8193 || !formula.StartsWith("=", StringComparison.Ordinal)) throw new InvalidDataException("Invalid defined-name formula.");
            bool hidden = (string?)element.Attribute(Ss + "Hidden") is string flag && SpreadsheetXmlGeometry.Flag(flag);
            string expression = ExcelFormulaSyntaxTree.Parse(formula.Substring(1), ExcelReferenceStyle.R1C1, 1, 1)
                .ConvertReferences(ExcelReferenceStyle.A1);
            OfficeXmlNode definition = ExcelDocument.AppendDefinedName(names, name, expression, scope);
            definition.SetBooleanAttribute("hidden", hidden);
        }
    }

    internal static void WriteNames(XmlWriter writer, OfficeXmlNode workbook, uint? scope, SpreadsheetXmlContext context) {
        var names = workbook.Child(Ns, "definedNames").Children(Ns, "definedName").ToList()
            .Where(item => item.UInt32Attribute("localSheetId") == scope).ToArray();
        if (names.Length == 0) return;
        writer.WriteStartElement("Names", Ss.NamespaceName);
        foreach (OfficeXmlNode name in names) {
            context.Options.CancellationToken.ThrowIfCancellationRequested();
            writer.WriteStartElement("NamedRange", Ss.NamespaceName);
            string text = name.Attribute("name") ?? throw new InvalidDataException("Unnamed defined name.");
            if (text.StartsWith("_xlnm.", StringComparison.Ordinal)) text = text.Substring(6);
            writer.WriteAttributeString("ss", "Name", Ss.NamespaceName, text);
            writer.WriteAttributeString("ss", "RefersTo", Ss.NamespaceName, "=" + ExcelFormulaSyntaxTree.Parse(name.InnerText).ConvertReferences(ExcelReferenceStyle.R1C1, 1, 1));
            if (name.BooleanAttribute("hidden") == true) writer.WriteAttributeString("ss", "Hidden", Ss.NamespaceName, "1");
            foreach (var attribute in name.Attributes())
                if (attribute.LocalName is not "name" and not "localSheetId" and not "hidden") context.Omitted("defined-name metadata " + attribute.LocalName);
            writer.WriteEndElement();
        }
        writer.WriteEndElement();
    }

    internal static Dictionary<string, XElement> WriteCellMetadata(SpreadsheetXmlPackage package, OfficeXmlNode worksheet, string partName,
        IReadOnlyList<OfficeOpcRelationship> relationships, SpreadsheetXmlColors colors, SpreadsheetXmlContext context) {
        var result = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
        foreach (OfficeXmlNode link in worksheet.Child(Ns, "hyperlinks").Children(Ns, "hyperlink")) {
            string reference = link.Attribute("ref") ?? string.Empty;
            if (!ExcelReference.TryParse(reference, out var parsed) || parsed?.Kind != ExcelReferenceKind.Cell) { context.Omitted("range hyperlinks"); continue; }
            string? id = link.Attribute(OfficeXmlNamespaces.Relationships, "id");
            string? target = id != null ? relationships.FirstOrDefault(item => item.Type == HyperlinkRelationship && item.Id == id)?.Target : null;
            if (link.Attribute("location") is string location) target = target == null ? "#" + location : target + "#" + location;
            if (target == null) { context.Omitted("unresolved hyperlink"); continue; }
            XElement cell = Get(reference);
            cell.SetAttributeValue(Ss + "HRef", target);
            if (link.Attribute("tooltip") is string tooltip) cell.SetAttributeValue(X + "HRefScreenTip", tooltip);
        }
        OfficeXmlNode comments = package.Read(package.RelatedPart(partName, "comments"));
        var authors = comments.Child(Ns, "authors").Children(Ns, "author").ToList();
        foreach (OfficeXmlNode comment in comments.Child(Ns, "commentList").Children(Ns, "comment")) {
            string reference = comment.Attribute("ref") ?? throw new InvalidDataException("Comment has no cell reference.");
            uint author = comment.UInt32Attribute("authorId") ?? 0;
            if (author >= authors.Count) throw new InvalidDataException("Invalid comment author index.");
            OfficeXmlNode text = comment.Child(Ns, "text");
            var node = new XElement(Ss + "Comment", new XAttribute(Ss + "Author", authors[(int)author].InnerText),
                new XElement(Ss + "Data", text.ChildText(Ns, "t") ?? string.Empty));
            if (text.Child(Ns, "r").Exists) {
                XElement data = node.Element(Ss + "Data")!; data.RemoveNodes();
                using var writer = data.CreateWriter();
                SpreadsheetXmlRichText.Write(writer, text, colors, context);
            }
            Get(reference).Add(node);
        }
        return result;
        XElement Get(string reference) {
            if (!result.TryGetValue(reference, out XElement? item)) result[reference] = item = new XElement(Ss + "Cell");
            return item;
        }
    }
}
