$timeline = @(
    [pscustomobject]@{ 'Time (UTC)' = '09:10'; Event = 'Queue change applied';     Evidence = 'Change log CH-014'; Effect = 'New acknowledgements wait' }
    [pscustomobject]@{ 'Time (UTC)' = '09:18'; Event = 'Delay alert raised';       Evidence = 'Queue-age monitor'; Effect = 'Operations investigates' }
    [pscustomobject]@{ 'Time (UTC)' = '09:36'; Event = 'Previous config restored'; Evidence = 'Recovery log';      Effect = 'Queue drains' }
    [pscustomobject]@{ 'Time (UTC)' = '09:48'; Event = 'Service verified';         Evidence = 'Delivery checks';   Effect = 'Normal operation resumes' }
)

New-OfficeWord -Path .\post-incident-review.docx -Theme Modern {
    Set-OfficeWordPageSetup -PageSize A4
    Set-OfficeWordDocumentProperty -Name Title -Value 'Post-incident review'
    WordFooter {
        WordParagraph {
            WordTabStop 16cm -Alignment Right
            WordText "Post-incident review`tPage "
            WordField Page
            WordText ' of '
            WordField NumPages
        }
    }

    WordParagraph 'Post-incident review' -Style Title
    WordParagraph 'Incident INC-042, request acknowledgements, 8 September 2026' -Style Subtitle
    WordParagraph 'A queue configuration change delayed request acknowledgements for 38 minutes. No request records were lost.'

    WordHeading 'What happened' -Level 1
    $table = WordTable $timeline -Style ListTable6ColorfulAccent1 -Layout AutoFitToWindow -PassThru
    $table | Get-OfficeWordTableCell | ForEach-Object Paragraphs |
        Set-OfficeWordParagraph -SpacingBefore 4 -SpacingAfter 4

    WordHeading 'Contributing conditions' -Level 1
    WordParagraph 'The change passed a basic send check, but the test did not include a backlog. The monitor detected the delay; the runbook lacked the configuration rollback step.'

    WordHeading 'Corrective actions' -Level 1
    WordList {
        WordListItem 'Engineering: add a backlog case to the change check by 18 September.'
        WordListItem 'Operations: rehearse the documented rollback by 25 September.'
        WordListItem 'Service owner: verify both actions in the October review.'
    }
}
