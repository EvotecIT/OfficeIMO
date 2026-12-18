using OfficeIMO.Visio.Diagrams;
using OfficeIMO.Visio.Stencils;

namespace OfficeIMO.Visio {
    internal static partial class VisioGallerySamples {
        /// <summary>
        /// Creates a data-driven process governance review graph that demonstrates approval, evidence, policy, exception, and audit flows.
        /// </summary>
        /// <param name="path">Target VSDX file path.</param>
        internal static VisioDocument CreateProcessGovernanceReviewGraph(string path) {
            VisioGraphNodeRecord requester = CreateNode("requester", "Business Request", VisioStencils.CollaborationBusiness, "document", "record");
            requester.IsRoot = true;
            requester.SetShapeData("Intake", "ServiceNow");

            VisioGraphNodeRecord triage = CreateNode("triage", "Triage Meeting", VisioStencils.CollaborationBusiness, "meeting", "workshop");
            triage.SetShapeData("Owner", "Process Office");

            VisioGraphNodeRecord policy = CreateNode("policy", "Policy Check", VisioStencils.SecurityIdentity, "policy", "control");
            policy.SetShapeData("Framework", "ISO 27001");

            VisioGraphNodeRecord riskDecision = CreateNode("risk-decision", "Risk Accepted?", VisioStencils.Flowchart, "decision", "branch");
            riskDecision.SetShapeData("Gate", "Risk acceptance");

            VisioGraphNodeRecord approval = CreateNode("approval", "CAB Approval", VisioStencils.CollaborationBusiness, "approval", "sign-off");
            approval.SetShapeData("Sla", "2 business days");
            approval.HyperlinkAddress = "https://example.org/process/cab";
            approval.HyperlinkDescription = "CAB review board";

            VisioGraphNodeRecord implementation = CreateNode("implementation", "Implement Change", VisioStencils.Flowchart, "process", "task");
            implementation.SetShapeData("Window", "Approved maintenance");

            VisioGraphNodeRecord exception = CreateNode("exception", "Exception Path", VisioStencils.Flowchart, "off-page", "connector");
            exception.SetShapeData("Escalation", "Executive sponsor");

            VisioGraphNodeRecord evidence = CreateNode("evidence", "Evidence Pack", VisioStencils.CollaborationBusiness, "document", "record");
            evidence.SetShapeData("Required", "Rollback, tests, approvals");

            VisioGraphNodeRecord audit = CreateNode("audit", "Audit Trail", VisioStencils.SecurityIdentity, "audit", "evidence");
            audit.SetShapeData("Retention", "7 years");

            VisioGraphNodeRecord notification = CreateNode("notification", "Stakeholder Notice", VisioStencils.CollaborationBusiness, "message", "notification");
            notification.SetShapeData("Audience", "Service owners");

            VisioGraphEdgeRecord submit = new("submit-request", "requester", "triage") {
                Label = "submit"
            };
            submit.SetShapeData("Channel", "ticket");

            VisioGraphEdgeRecord assess = new("triage-policy-assess", "triage", "policy") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "assess"
            };
            assess.SetShapeData("Checklist", "impact, owner, scope");

            VisioGraphEdgeRecord evaluate = new("policy-risk-evaluate", "policy", "risk-decision") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "evaluate"
            };
            evaluate.SetShapeData("Criterion", "policy fit");

            VisioGraphEdgeRecord approve = new("risk-approval-yes", "risk-decision", "approval") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "yes"
            };
            approve.SetShapeData("Decision", "approved");

            VisioGraphEdgeRecord implement = new("approval-implementation-authorize", "approval", "implementation") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "authorize"
            };
            implement.SetShapeData("Control", "CAB minutes");

            VisioGraphEdgeRecord exceptionPath = new("risk-exception-no", "risk-decision", "exception") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "no"
            };
            exceptionPath.SetShapeData("Decision", "exception required");

            VisioGraphEdgeRecord exceptionReview = new("exception-approval-sponsor", "exception", "approval") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "sponsor"
            };
            exceptionReview.SetShapeData("Required", "risk sign-off");

            VisioGraphEdgeRecord evidencePack = new("implementation-evidence-pack", "implementation", "evidence") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "evidence"
            };
            evidencePack.SetShapeData("Artifacts", "test log, backout proof");

            VisioGraphEdgeRecord archive = new("evidence-audit-archive", "evidence", "audit") {
                Kind = VisioGraphConnectorKind.Data,
                Label = "archive"
            };
            archive.SetShapeData("Retention", "7 years");

            VisioGraphEdgeRecord notify = new("implementation-notification", "implementation", "notification") {
                Kind = VisioGraphConnectorKind.Control,
                Label = "notify"
            };
            notify.SetShapeData("Timing", "pre/post change");

            VisioGraphClusterRecord intakeCluster = new("intake-cluster", "Intake and Assessment", new[] { "requester", "triage", "policy", "risk-decision" });
            intakeCluster.SetShapeData("Owner", "Process Office");
            intakeCluster.HyperlinkAddress = "https://example.org/runbooks/process-intake";
            intakeCluster.HyperlinkDescription = "Process intake runbook";

            VisioGraphClusterRecord governanceCluster = new("governance-cluster", "Governance and Execution", new[] { "approval", "implementation", "exception" });
            governanceCluster.SetShapeData("Owner", "Change Advisory Board");

            VisioGraphClusterRecord evidenceCluster = new("process-evidence-cluster", "Evidence, Notice, and Audit", new[] { "notification", "evidence", "audit" });
            evidenceCluster.SetShapeData("Retention", "7 years");

            return VisioDocument.Create(path)
                .GraphDiagram("Process Governance Review Graph", graph => graph
                    .Title("Change Governance and Evidence Flow")
                    .Theme(VisioStyleTheme.Process())
                    .Layout(VisioGraphLayout.Layered)
                    .Direction(VisioGraphDirection.LeftToRight)
                    .Legend()
                    .PageSize(OfficeLength.Inches(20.6), OfficeLength.Inches(9.8))
                    .Margins(OfficeLength.Inches(0.8), OfficeLength.Inches(0.9), OfficeLength.Inches(0.8), OfficeLength.Inches(0.85))
                    .NodeSize(OfficeLength.Inches(1.42), OfficeLength.Inches(0.76))
                    .Spacing(OfficeLength.Inches(0.92), OfficeLength.Inches(1.3))
                    .Import(
                        new[] { requester, triage, policy, riskDecision, approval, implementation, exception, evidence, audit, notification },
                        new[] { submit, assess, evaluate, approve, implement, exceptionPath, exceptionReview, evidencePack, archive, notify },
                        new[] { intakeCluster, governanceCluster, evidenceCluster }));
        }
    }
}
