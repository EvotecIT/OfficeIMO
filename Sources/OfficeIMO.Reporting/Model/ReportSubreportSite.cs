namespace OfficeIMO.Reporting.Model;

internal enum ReportBandKind { ReportHeader, ReportFooter, PageHeader, PageFooter, Detail, GroupHeader, GroupFooter }

/// <summary>Identifies where the parent invokes a subreport, independently of the child definition it invokes.</summary>
internal sealed record ReportSubreportSite(ReportBandKind Band, string SectionName, int SectionOrdinal, string ObjectName);
