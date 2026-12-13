$actions = @(
    [pscustomobject]@{ Action = 'Confirm pilot participants'; Owner = 'Product';    Due = '18 September' }
    [pscustomobject]@{ Action = 'Publish the support guide';  Owner = 'Support';    Due = '21 September' }
    [pscustomobject]@{ Action = 'Exercise recovery';          Owner = 'Operations'; Due = '23 September' }
)

New-OfficeWord -Path .\meeting-minutes.docx -Theme Modern {
    Set-OfficeWordPageSetup -PageSize A4
    Set-OfficeWordDocumentProperty -Name Title -Value 'Delivery review minutes'
    WordFooter {
        WordParagraph {
            WordTabStop 16cm -Alignment Right
            WordText "Delivery review minutes`tPage "
            WordField Page
            WordText ' of '
            WordField NumPages
        }
    }

    WordParagraph 'Delivery review minutes' -Style Title
    WordParagraph '14 September 2026, facilitated by Jordan Lee' -Style Subtitle
    WordParagraph 'Attendees: Product, Engineering, Operations and Support. The team reviewed pilot readiness and agreed who prepares the first week.'

    WordHeading 'Decisions' -Level 1
    WordList {
        WordListItem 'Start the pilot with the support team before inviting all departments.'
        WordListItem 'Keep the current escalation route during the first two weeks.'
    }

    WordHeading 'Actions to follow up' -Level 1
    $table = WordTable $actions -Style ListTable6ColorfulAccent1 -Layout AutoFitToWindow -PassThru
    $table | Get-OfficeWordTableCell | ForEach-Object Paragraphs |
        Set-OfficeWordParagraph -SpacingBefore 4 -SpacingAfter 4

    WordHeading 'Next meeting' -Level 1
    WordParagraph '28 September, 10:00: review pilot feedback and decide whether to expand access.'
}
