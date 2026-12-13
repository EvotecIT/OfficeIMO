$deliverables = @(
    [pscustomobject]@{ Deliverable = 'Data mapping';      Owner = 'Analyst';       'Acceptance evidence' = 'Five agreed sample records';     Target = 'Week 1' }
    [pscustomobject]@{ Deliverable = 'Report generator';  Owner = 'Engineer';      'Acceptance evidence' = 'DOCX and PDF from each record';  Target = 'Week 3' }
    [pscustomobject]@{ Deliverable = 'Operator handover'; Owner = 'Delivery lead'; 'Acceptance evidence' = 'Owner completes an unaided run'; Target = 'Week 4' }
)

New-OfficeWord -Path .\statement-of-work.docx -Theme Modern {
    Set-OfficeWordPageSetup -PageSize A4
    Set-OfficeWordDocumentProperty -Name Title -Value 'Statement of work'
    WordFooter {
        WordParagraph {
            WordTabStop 16cm -Alignment Right
            WordText "Statement of work`tPage "
            WordField Page
            WordText ' of '
            WordField NumPages
        }
    }

    WordParagraph 'Statement of work' -Style Title
    WordParagraph 'SOW-018, document automation for Northwind' -Style Subtitle
    WordParagraph 'Deliver an editable reporting workflow with a clear boundary between implementation and acceptance.'

    WordHeading 'Deliverables and acceptance' -Level 1
    $table = WordTable $deliverables -Style ListTable6ColorfulAccent1 -Layout AutoFitToWindow -PassThru
    $table | Get-OfficeWordTableCell | ForEach-Object Paragraphs |
        Set-OfficeWordParagraph -SpacingBefore 4 -SpacingAfter 4

    WordHeading 'Scope and change control' -Level 1
    WordParagraph 'The work includes one approved data source, one report layout and a repeatable export command. Hosting, new data connectors and production rollout are excluded. Both parties record the effect of a change on cost, dates and acceptance before it starts.'

    WordHeading 'Next actions' -Level 1
    WordList {
        WordListItem 'Northwind: approve the sample data and layout.'
        WordListItem 'Delivery lead: record acceptance for each deliverable.'
        WordListItem 'Both parties: agree any scope change before implementation.'
    }
}
