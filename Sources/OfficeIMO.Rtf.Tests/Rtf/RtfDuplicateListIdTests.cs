using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfDuplicateListIdTests {
    [Fact]
    public void ListTableThatRepeatsAnIdSavesWithTheLastDefinition() {
        const string rtf = "{\\rtf1\\ansi" +
            "{\\*\\listtable" +
            "{\\list\\listtemplateid11{\\listlevel\\levelnfc0{\\leveltext\\'02\\'00.;}{\\levelnumbers\\'01;}}\\listid2}" +
            "{\\list\\listtemplateid22{\\listlevel\\levelnfc23{\\leveltext\\'01*;}{\\levelnumbers;}}\\listid2}}" +
            "{\\*\\listoverridetable{\\listoverride\\listid2\\listoverridecount0\\ls1}{\\listoverride\\listid2\\listoverridecount0\\ls1}}" +
            "\\pard\\ls1 Item\\par}";

        string saved = RtfDocument.Parse(rtf).Document.ToRtf().Value;

        RtfListDefinition definition = Assert.Single(RtfDocument.Parse(saved).Document.ListDefinitions, item => item.Id == 2);
        Assert.Equal(22, definition.TemplateId);
    }
}
