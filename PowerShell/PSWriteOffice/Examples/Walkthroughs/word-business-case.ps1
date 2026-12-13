$options = @(
    [pscustomobject]@{ Option = 'Keep current queues';       'One-off cost' = 'EUR 0';     'Monthly saving' = 'EUR 0';     'Trade-off' = 'Manual triage continues' }
    [pscustomobject]@{ Option = 'Improve the existing form'; 'One-off cost' = 'EUR 4,800'; 'Monthly saving' = 'EUR 700';   'Trade-off' = 'Limited reporting' }
    [pscustomobject]@{ Option = 'Build a shared intake';     'One-off cost' = 'EUR 9,600'; 'Monthly saving' = 'EUR 1,200'; 'Trade-off' = 'Needs an owning team' }
)

$savings = @(
    [pscustomobject]@{ Month = 'Month 3'; 'Improve the form' = 2100; 'Shared intake' = 3600 }
    [pscustomobject]@{ Month = 'Month 6'; 'Improve the form' = 4200; 'Shared intake' = 7200 }
    [pscustomobject]@{ Month = 'Month 9'; 'Improve the form' = 6300; 'Shared intake' = 10800 }
    [pscustomobject]@{ Month = 'Month 12'; 'Improve the form' = 8400; 'Shared intake' = 14400 }
)

New-OfficeWord -Path .\business-case.docx -Theme Modern {
    Set-OfficeWordPageSetup -PageSize A4
    Set-OfficeWordDocumentProperty -Name Title -Value 'Business case: service intake'
    WordFooter {
        WordParagraph {
            WordTabStop 16cm -Alignment Right
            WordText "Business case: service intake`tPage "
            WordField Page
            WordText ' of '
            WordField NumPages
        }
    }

    WordParagraph 'Business case: service intake' -Style Title
    WordParagraph 'Northwind investment review, September 2026' -Style Subtitle
    WordParagraph 'Decide whether a shared intake form is worth a six-week pilot. The baseline is 240 requests per month, and 70 of them need manual reassignment.'

    WordHeading 'Compare the options' -Level 1
    $table = WordTable $options -Style ListTable6ColorfulAccent1 -Layout AutoFitToWindow -PassThru
    $table | Get-OfficeWordTableCell | ForEach-Object Paragraphs |
        Set-OfficeWordParagraph -SpacingBefore 4 -SpacingAfter 4
    WordParagraph {
        WordChart -Type ColumnClustered -InputObject $savings -Category Month -Value 'Improve the form', 'Shared intake' `
            -Title 'Cumulative saving (EUR)' -SeriesColor '3E63DD', 'F59E0B' -LegendPosition Bottom -FitToPageWidth -Height 6cm
    }

    WordHeading 'Recommendation' -Level 1
    WordParagraph 'Pilot the existing-form improvement first. At the estimated saving it pays back in about seven months; at half the saving, in about fourteen.'

    WordHeading 'Next actions' -Level 1
    WordList {
        WordListItem 'Finance: replace estimates with a full cost model.'
        WordListItem 'Operations: measure triage time before and during the pilot.'
        WordListItem 'Sponsor: review results before committing to a wider rollout.'
    }
}
