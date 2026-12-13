New-OfficeWord -Path .\research-brief.docx -Theme Modern {
    Set-OfficeWordPageSetup -PageSize A4
    Set-OfficeWordDocumentProperty -Name Title -Value 'Customer research brief'
    WordFooter {
        WordParagraph {
            WordTabStop 16cm -Alignment Right
            WordText "Customer research brief`tPage "
            WordField Page
            WordText ' of '
            WordField NumPages
        }
    }

    WordParagraph 'Customer research brief' -Style Title
    WordParagraph 'Northwind request portal, September 2026' -Style Subtitle
    WordParagraph 'Where do people lose confidence after submitting a request? We watched ten customers complete the same task.'

    WordHeading 'What we observed' -Level 1
    WordParagraph {
        WordText 'Seven of ten participants looked for an acknowledgement before leaving the portal.'
        WordFootnote 'Moderated sessions, 1 to 4 September 2026, ten participants, task 2.'
    }
    WordParagraph {
        WordText 'Four participants reopened their request because the next step was unclear.'
        WordFootnote 'Observation log, sessions 02, 04, 07 and 09.'
    }

    WordHeading 'Recommendation' -Level 1
    WordParagraph 'Show the request identifier, owning team and next expected update immediately after submission.'
    WordList {
        WordListItem 'Prototype a confirmation panel with a visible request identifier.'
        WordListItem 'Test whether participants can explain what happens next.'
        WordListItem 'Measure repeat contact separately from page revisits.'
    }

    WordHeading 'Limits and next study' -Level 1
    WordParagraph 'A small moderated sample reveals usability problems; it does not establish population-wide rates. A follow-up survey in October measures how often each problem occurs.'
}
