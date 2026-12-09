using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        private const string OrderNamespace = "urn:officeimo:orders";
        private const string OrderMappings = "xmlns:ns0='urn:officeimo:orders'";

        [Fact]
        public void ContentControlsBoundToCustomXmlStayInStepWithTheirPart() {
            byte[] bytes;
            string storeItemId;
            using (WordDocument document = WordDocument.Create()) {
                WordCustomXmlPart part = document.AddCustomXmlPart(
                    $"<ns0:order xmlns:ns0=\"{OrderNamespace}\" status=\"open\"><ns0:customer>Contoso</ns0:customer></ns0:order>");
                storeItemId = part.StoreItemId!;
                Assert.Equal(OrderNamespace, part.RootNamespace);
                Assert.Equal(new[] { OrderNamespace }, part.SchemaReferences);

                WordStructuredDocumentTag customer = document.AddStructuredDocumentTag("placeholder", "Customer", "customer")
                    .Bind(part, "/ns0:order[1]/ns0:customer[1]", OrderMappings);
                WordStructuredDocumentTag status = document.AddStructuredDocumentTag("", "Status", "status")
                    .Bind(part, "/ns0:order[1]/@status", OrderMappings);
                Assert.Equal("Contoso", customer.Text);
                Assert.Equal("open", status.Text);
                Assert.Throws<ArgumentException>(() => document.AddStructuredDocumentTag("x").Bind(part, "/ns0:order[1]/ns0:missing[1]", OrderMappings));

                // The control writes the node, and new XML updates the controls.
                customer.Text = "Fabrikam";
                Assert.Contains(">Fabrikam<", part.Xml);
                part.Xml = $"<ns0:order xmlns:ns0=\"{OrderNamespace}\" status=\"shipped\"><ns0:customer>Northwind</ns0:customer></ns0:order>";
                Assert.Equal("Northwind", customer.Text);
                Assert.Equal("shipped", status.Text);
                bytes = document.ToBytes();
            }

            using (var stream = new MemoryStream(bytes))
            using (WordprocessingDocument package = WordprocessingDocument.Open(stream, false)) {
                CustomXmlPart customXml = Assert.Single(package.MainDocumentPart!.CustomXmlParts);
                Assert.Equal(storeItemId, customXml.CustomXmlPropertiesPart!.DataStoreItem!.ItemId!.Value);
                using (var reader = new StreamReader(customXml.GetStream())) Assert.Contains("Northwind", reader.ReadToEnd());
                List<DataBinding> bindings = package.MainDocumentPart.Document!.Body!.Descendants<DataBinding>().ToList();
                Assert.Equal(2, bindings.Count);
                Assert.All(bindings, binding => Assert.Equal(storeItemId, binding.StoreItemId!.Value));
                Assert.Equal("/ns0:order[1]/ns0:customer[1]", bindings[0].XPath!.Value);
                Assert.Equal(OrderMappings, bindings[0].PrefixMappings!.Value);
            }

            using WordDocument reloaded = WordDocument.Load(new MemoryStream(bytes));
            Assert.Empty(reloaded.ValidateDocument());
            WordCustomXmlPart reloadedPart = reloaded.GetCustomXmlPart(OrderNamespace)!;
            Assert.Equal(storeItemId, reloaded.GetCustomXmlPart(storeItemId.Trim('{', '}'))!.StoreItemId);
            WordStructuredDocumentTag reloadedCustomer = reloaded.StructuredDocumentTags.First(control => control.Tag == "customer");
            Assert.Equal("Northwind", reloadedCustomer.Text);
            Assert.Equal(storeItemId, reloadedCustomer.DataBindingStoreItemId);
            reloadedCustomer.Text = "Litware";
            Assert.Contains(">Litware<", reloadedPart.Xml);
        }
    }
}
