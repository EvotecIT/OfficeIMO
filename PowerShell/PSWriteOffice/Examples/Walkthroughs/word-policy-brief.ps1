$rules = @(
    [pscustomobject]@{ Space = 'Desk';         'Book ahead' = 'Same day';       'Release by' = '10:00 if unused' }
    [pscustomobject]@{ Space = 'Meeting room'; 'Book ahead' = 'Up to 4 weeks';  'Release by' = '15 minutes before the start' }
    [pscustomobject]@{ Space = 'Project room'; 'Book ahead' = 'Up to 3 months'; 'Release by' = 'Weekly with the Workplace team' }
)

New-OfficeWord -Path .\policy-brief.docx -Theme Modern {
    Set-OfficeWordPageSetup -PageSize A4
    Set-OfficeWordDocumentProperty -Name Title -Value 'Shared workspace guide'
    WordFooter {
        WordParagraph {
            WordTabStop 16cm -Alignment Right
            WordText "Shared workspace guide`tPage "
            WordField Page
            WordText ' of '
            WordField NumPages
        }
    }

    WordParagraph 'Shared workspace guide' -Style Title
    WordParagraph 'Version 1.0, next review March 2027' -Style Subtitle
    WordParagraph 'How we reserve shared desks and meeting spaces. It applies to everyone using the office, including visitors and project teams.'

    WordHeading 'Reserve the space' -Level 1
    WordParagraph 'Book the desk or room you need. Include setup time and release unused bookings so another team can use the space.'

    WordHeading 'Rules at a glance' -Level 1
    $table = WordTable $rules -Style ListTable6ColorfulAccent1 -Layout AutoFitToWindow -PassThru
    $table | Get-OfficeWordTableCell | ForEach-Object Paragraphs |
        Set-OfficeWordParagraph -SpacingBefore 4 -SpacingAfter 4

    WordHeading 'Leave it ready for the next person' -Level 1
    WordList {
        WordListItem 'Remove personal items and dispose of waste.'
        WordListItem 'Return adapters and equipment to the labelled storage area.'
        WordListItem 'Report damaged equipment to the Workplace team.'
    }

    WordHeading 'Exceptions' -Level 1
    WordParagraph 'Contact the Workplace team for accessible equipment, recurring project space, or a visitor group.'
}
