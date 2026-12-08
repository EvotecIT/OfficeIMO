#region QuickStart
using System.IO;
using OfficeIMO.Rtf;

RtfDocument document = RtfDocument.Create();
document.AddParagraph().AddText("Quarterly report").Bold();
document.AddParagraph("Prepared by OfficeIMO");
File.WriteAllText("Report.rtf", document.ToRtf().Value);

RtfDocument parsed = RtfDocument.Parse(File.ReadAllText("Report.rtf")).Document;
#endregion
