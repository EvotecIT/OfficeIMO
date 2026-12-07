namespace OfficeIMO.Reporting;

/// <summary>A presentation loss accepted at compile time, with the outputs it affects.</summary>
internal sealed record ReportAcceptedLoss(OfficeDiagnostic Diagnostic, ReportOutputs Outputs);
