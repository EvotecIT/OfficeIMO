$evidence = @(
    [pscustomobject]@{ Option = 'Cedar'; 'Request ownership' = 'Named owner and queue history shown'; 'Data export' = 'CSV and attachment export demonstrated'; 'Recovery evidence' = 'Restore exercise supplied'; 'Commercial question' = 'Confirm support response window' }
    [pscustomobject]@{ Option = 'Birch'; 'Request ownership' = 'Queue ownership shown; individual handoff unclear'; 'Data export' = 'CSV shown; attachments untested'; 'Recovery evidence' = 'Procedure supplied; exercise pending'; 'Commercial question' = 'Confirm annual uplift' }
    [pscustomobject]@{ Option = 'Maple'; 'Request ownership' = 'Ownership and escalation demonstrated'; 'Data export' = 'Full export due in the pilot'; 'Recovery evidence' = 'Restore exercise supplied'; 'Commercial question' = 'Confirm exit assistance' }
)

New-OfficeWord -Path .\supplier-evaluation.docx -Theme Modern {
    Set-OfficeWordPageSetup -PageSize A4
    Set-OfficeWordDocumentProperty -Name Title -Value 'Supplier evaluation'
    WordFooter {
        WordParagraph {
            WordText 'Supplier evaluation, page '
            WordField Page
            WordText ' of '
            WordField NumPages
        }
    }

    WordParagraph 'Supplier evaluation' -Style Title
    WordParagraph 'Northwind Procurement, support platform shortlist' -Style Subtitle
    WordHeading 'Decision to make' -Level 1
    WordParagraph 'Choose a support platform for a 25-person operations team. The selected service must support clear ownership, exportable records and a tested recovery process.'
    WordHeading 'Evaluation approach' -Level 1
    WordList {
        WordListItem 'Demonstrate the same request journey with every supplier.'
        WordListItem 'Record evidence separately from claims made during the demonstration.'
        WordListItem 'Keep unresolved questions visible before signing.'
    }
    WordHeading 'Recommendation' -Level 1
    WordParagraph 'Take Cedar to a controlled pilot. Confirm export completeness and escalation coverage before making a final selection.'

    # The wide table gets its own landscape page; the narrative stays portrait.
    WordSection {
        Set-OfficeWordPageSetup -PageSize A4 -Orientation Landscape
        WordHeading 'Evidence comparison' -Level 1
        WordParagraph 'What each supplier showed in the demonstration, and what is still open.'
        $table = WordTable $evidence -Style ListTable6ColorfulAccent1 -Layout AutoFitToWindow -PassThru
        $table | Get-OfficeWordTableCell | ForEach-Object Paragraphs |
            Set-OfficeWordParagraph -SpacingBefore 4 -SpacingAfter 4
    }
}
