$milestones = @(
    [pscustomobject]@{ Milestone = 'Discovery'; Owner = 'Product';     Due = '2 October';   'Acceptance evidence' = 'Reviewed service journey' }
    [pscustomobject]@{ Milestone = 'Pilot';     Owner = 'Engineering'; Due = '13 November'; 'Acceptance evidence' = 'Ten completed pilot requests' }
    [pscustomobject]@{ Milestone = 'Launch';    Owner = 'Operations';  Due = '11 December'; 'Acceptance evidence' = 'Support and recovery walkthrough' }
)

New-OfficeWord -Path .\project-charter.docx -Theme Modern {
    Set-OfficeWordPageSetup -PageSize A4
    Set-OfficeWordDocumentProperty -Name Title -Value 'Project charter'
    WordFooter {
        WordParagraph {
            WordTabStop 16cm -Alignment Right
            WordText "Project charter`tPage "
            WordField Page
            WordText ' of '
            WordField NumPages
        }
    }

    WordParagraph 'Project charter' -Style Title
    WordParagraph 'Northwind customer portal, version 1.0' -Style Subtitle
    WordParagraph 'Give the delivery team one agreed reference for the outcome, scope, and acceptance decision.'

    WordParagraph {
        Set-OfficeWordParagraph -Style Heading1
        WordText 'Outcome and boundaries'
        WordBookmark 'Scope'
    }
    WordList {
        WordListItem 'Provide a single place to submit and track service requests.'
        WordListItem 'Include request history and a clear escalation path.'
        WordListItem 'Keep billing and account administration outside this release.'
    }

    WordHeading 'Delivery milestones' -Level 1
    $table = WordTable $milestones -Style ListTable6ColorfulAccent1 -Layout AutoFitToWindow -PassThru
    $table | Get-OfficeWordTableCell | ForEach-Object Paragraphs |
        Set-OfficeWordParagraph -SpacingBefore 4 -SpacingAfter 4

    WordHeading 'Success measure' -Level 1
    WordParagraph 'At least 90% of pilot requests reach the right team without manual reassignment.'

    WordHeading 'Sponsor and escalation' -Level 1
    WordParagraph 'Maya Ellis, Customer Operations, sponsors the project and resolves scope questions within two working days.'
}
