#region QuickStart
using OfficeIMO;
using OfficeIMO.IWork;

var presentation = IWorkKeynoteDocument.Create(); // 960 x 540 points
var slide = presentation.AddSlide(OfficeColor.Parse("E6F2FF"));
slide.AddText("Quarterly review", OfficeLength.Points(60), OfficeLength.Points(100),
    OfficeLength.Points(840), OfficeLength.Points(120),
    fontFamily: "Arial", fontSize: OfficeLength.Points(40), color: OfficeColor.Parse("003366"));
slide.AddRichText(new[] {
    new IWorkTextRunData("Revenue ", bold: true),
    new IWorkTextRunData("up 12%"),
    new IWorkTextRunData(", two open risks", underline: true)
}, OfficeLength.Points(60), OfficeLength.Points(300), OfficeLength.Points(840), OfficeLength.Points(80));
presentation.Save("Review.key");
#endregion
