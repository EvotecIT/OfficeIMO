using System.IO;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public class ExcelFragmentMarkup {
        [Theory]
        [InlineData("<a></a>")]
        [InlineData("<a x='1' />")]
        public void ParsedRootWritesTheSameMarkupToAStreamAsToBytes(string xml) {
            byte[] markup = Encoding.UTF8.GetBytes(xml);
            OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
            using var streamed = new MemoryStream();

            tree.WriteFragment(tree.Root, streamed);

            Assert.Equal(Encoding.UTF8.GetString(tree.WriteFragment(tree.Root)), Encoding.UTF8.GetString(streamed.ToArray()));
        }
    }
}
