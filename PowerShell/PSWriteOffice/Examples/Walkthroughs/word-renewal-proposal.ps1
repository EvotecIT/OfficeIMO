$services = @(
    [pscustomobject]@{ Service = 'Request desk';      Coverage = 'Business hours'; 'Monthly fee' = 'EUR 2,400'; 'Review evidence' = 'Response-time report' }
    [pscustomobject]@{ Service = 'Platform care';     Coverage = 'Weekly review';  'Monthly fee' = 'EUR 1,100'; 'Review evidence' = 'Change and incident log' }
    [pscustomobject]@{ Service = 'Recovery exercise'; Coverage = 'Quarterly';      'Monthly fee' = 'EUR 600';   'Review evidence' = 'Observed restore record' }
)

New-OfficeWord -Path .\renewal-proposal.docx -Theme Modern {
    Set-OfficeWordPageSetup -PageSize A4
    Set-OfficeWordDocumentProperty -Name Title -Value 'Managed service renewal'
    WordFooter {
        WordParagraph {
            WordTabStop 16cm -Alignment Right
            WordText "Managed service renewal`tPage "
            WordField Page
            WordText ' of '
            WordField NumPages
        }
    }

    WordParagraph 'Managed service renewal' -Style Title
    WordParagraph 'Proposal for Northwind, 1 January to 31 December 2027' -Style Subtitle
    WordParagraph 'This proposal keeps the service scope, the price and the acceptance decision together for your renewal review. The total monthly fee is EUR 4,100, excluding tax.'

    WordHeading 'Service commitments' -Level 1
    $table = WordTable $services -Style ListTable6ColorfulAccent1 -Layout AutoFitToWindow -PassThru
    $table | Get-OfficeWordTableCell | ForEach-Object Paragraphs |
        Set-OfficeWordParagraph -SpacingBefore 4 -SpacingAfter 4

    WordHeading 'Term and exclusions' -Level 1
    WordParagraph 'The agreement runs for twelve months. Project delivery, emergency cover and third-party licence costs are quoted separately.'

    WordHeading 'Next actions' -Level 1
    WordList {
        WordListItem 'Service owner: confirm coverage hours and escalation contacts.'
        WordListItem 'Procurement: review the renewal and notice periods.'
        WordListItem 'Sponsor: accept the proposal or request a revised scope by 30 November.'
    }
}
