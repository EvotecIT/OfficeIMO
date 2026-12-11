using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Copies of XML between documents, as the Word comparison makes them.</summary>
public class OpenXmlXmlTreeImportTests {
    private const string MarkupCompatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    [Fact]
    public void ImportedMarkupCompatibilityPrefixesKeepTheNamespaceTheyHadWhereTheyWereWritten() {
        // The ignored prefix of <x> was bound by its first parent; it was then moved under an element that binds the
        // prefix to another namespace, and the destination binds it to a third.
        var namespaces = new OfficeXmlNamespaces.Table();
        byte[] sourceXml = Encoding.UTF8.GetBytes("<a xmlns:p=\"urn:outer\" xmlns:mc=\"" + MarkupCompatibility + "\"><r xmlns:p=\"urn:moved\"><x mc:Ignorable=\"p\"/></r><o><y mc:Ignorable=\"p\"/></o></a>");
        OfficeXmlTree source = OfficeXmlTree.Parse(sourceXml, sourceXml.Length, namespaces);
        int run = source.FirstChildOf(source.Root);
        int moved = source.FirstChildOf(run);
        int other = source.NextSiblingOf(run);
        source.Remove(moved);
        source.Append(other, moved);

        byte[] targetXml = Encoding.UTF8.GetBytes("<t xmlns:p=\"urn:target\"/>");
        OfficeXmlTree target = OfficeXmlTree.Parse(targetXml, targetXml.Length, namespaces);
        target.Append(target.Root, target.ImportElement(source, other));

        var written = new XmlDocument();
        written.LoadXml(Encoding.UTF8.GetString(target.WriteElement(target.Root)));
        XmlNode copy = written.DocumentElement!.FirstChild!;
        Assert.Equal("urn:outer", copy.SelectSingleNode("y")!.GetNamespaceOfPrefix("p"));
        Assert.Equal("urn:moved", copy.SelectSingleNode("x")!.GetNamespaceOfPrefix("p"));
        Assert.Equal("urn:target", written.DocumentElement.GetNamespaceOfPrefix("p"));
    }
}
