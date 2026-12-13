$options = @(
    [pscustomobject]@{ Option = 'Free-form documents';      Strength = 'Flexible for each team';      'Trade-off' = 'Hard to compare' }
    [pscustomobject]@{ Option = 'Shared document template'; Strength = 'Consistent review structure'; 'Trade-off' = 'Requires an owner' }
    [pscustomobject]@{ Option = 'Dashboard only';           Strength = 'Always available';            'Trade-off' = 'Harder to annotate offline' }
)

New-OfficeWord -Path .\decision-record.docx -Theme Modern {
    Set-OfficeWordPageSetup -PageSize A4
    Set-OfficeWordDocumentProperty -Name Title -Value 'Standardize the weekly service report'
    WordFooter {
        WordParagraph {
            WordTabStop 16cm -Alignment Right
            WordText "Standardize the weekly service report`tPage "
            WordField Page
            WordText ' of '
            WordField NumPages
        }
    }

    WordParagraph 'Standardize the weekly service report' -Style Title
    WordParagraph 'Decision record DR-014, accepted 14 September 2026' -Style Subtitle
    WordParagraph 'Teams prepare separate reports today. Reviewers need consistent measures and a clear place to find the supporting data.'

    WordHeading 'Options considered' -Level 1
    $table = WordTable $options -Style ListTable6ColorfulAccent1 -Layout AutoFitToWindow -PassThru
    $table | Get-OfficeWordTableCell | ForEach-Object Paragraphs |
        Set-OfficeWordParagraph -SpacingBefore 4 -SpacingAfter 4

    WordHeading 'Decision' -Level 1
    WordParagraph 'Use a shared document template, with links to the source dashboard for detailed investigation. Operations owns the template.'

    WordHeading 'Consequences' -Level 1
    WordList {
        WordListItem 'Every team reports the same five measures from October.'
        WordListItem 'Operations reviews the template once a quarter.'
        WordListItem 'Local commentary stays with the team that wrote it.'
    }

    WordHeading 'Revisit when' -Level 1
    WordParagraph 'The review audience changes, the reporting measures change, or preparation takes more than one hour per team.'
}
