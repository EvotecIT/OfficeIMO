using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioPackageRelationshipTests {
        [Fact]
        public void RelationshipLookupsFollowLaterEditsAndPartDeletion() {
            using VisioPackage package = VisioPackage.Create();
            VisioPackagePart pages = package.CreatePart("/visio/pages/pages.xml", "application/vnd.ms-visio.pages+xml");
            Assert.Empty(pages.GetRelationships());

            pages.CreateRelationship("urn:page", "page1.xml", "rId1");
            Assert.Equal("/visio/pages/page1.xml", pages.GetRelationship("rId1").TargetPartName);
            pages.CreateRelationship("urn:page", "page2.xml", "rId2");
            Assert.Equal("/visio/pages/page2.xml", pages.GetRelationship("rId2").TargetPartName);

            package.DeleteRelationship(pages.Name, "rId1");
            Assert.Throws<InvalidDataException>(() => pages.GetRelationship("rId1"));

            package.DeletePart(pages.Name);
            Assert.Empty(package.GetRelationships(pages.Name));
        }
    }
}
