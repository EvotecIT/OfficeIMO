$path = '.\Project-Status.docx'
$milestones = @(
    [pscustomobject]@{ Milestone = 'Discovery'; Owner = 'Product'; Progress = 100; Status = 'Done' }
    [pscustomobject]@{ Milestone = 'Implementation'; Owner = 'Engineering'; Progress = 72; Status = 'On track' }
    [pscustomobject]@{ Milestone = 'Pilot'; Owner = 'Operations'; Progress = 35; Status = 'At risk' }
)
$trend = @(
    [pscustomobject]@{ Week = 'W1'; Complete = 18 }
    [pscustomobject]@{ Week = 'W2'; Complete = 37 }
    [pscustomobject]@{ Week = 'W3'; Complete = 55 }
    [pscustomobject]@{ Week = 'W4'; Complete = 72 }
)

New-OfficeWord -Path $path {
    WordSection {
        WordHeader { WordParagraph -Text 'Northwind migration | Weekly status' -Style Heading2 }
        WordFooter {
            WordText 'Internal | Page '
            WordPageNumber -IncludeTotal
        }

        WordParagraph -Text 'Northwind Migration' -Style Heading1
        WordParagraph -Text 'Weekly project status' -Style Heading2
        WordParagraph {
            WordText 'Overall status: ' -Bold
            WordText 'On track' -Bold -Color SeaGreen
            WordText '. The pilot needs an owner decision on the final rollout window.'
        }

        WordParagraph -Text 'Executive summary' -Style Heading1
        WordList -Style Bulleted {
            WordListItem -Text 'Core implementation is 72% complete.'
            WordListItem -Text 'No critical defects are open.'
            WordListItem -Text 'The pilot date is the only decision needed this week.'
        }

        WordParagraph -Text 'Milestones' -Style Heading1
        WordTable -InputObject $milestones -Style GridTable4Accent1 -Layout AutoFitToWindow {
            WordTableCondition -FilterScript { $_.Status -eq 'At risk' } -BackgroundColor '#FEE2E2'
            WordTableCondition -FilterScript { $_.Status -eq 'Done' } -BackgroundColor '#DCFCE7'
        }

        WordParagraph -Style Heading1 {
            WordText 'Delivery trend'
            Set-OfficeWordParagraph -SpacingBefore 12 -SpacingAfter 6 -KeepWithNext:$true
        }
        WordChart -Type Line -InputObject $trend -Category Week -Value Complete -Title 'Completion by week (%)' -FitToPageWidth -Height 190

        WordParagraph -Style Heading1 {
            WordText 'Decision'
            Set-OfficeWordParagraph -SpacingBefore 12 -SpacingAfter 6 -KeepWithNext:$true
        }
        WordParagraph {
            Set-OfficeWordParagraph -SpacingAfter 4 -KeepWithNext:$true
            WordText -Bold 'Approve the pilot window: '
            WordCheckBox -Alias 'PilotApproved' -Tag 'pilot-approved'
        }
        WordParagraph {
            Set-OfficeWordParagraph -KeepLinesTogether:$true
            WordText 'Target review date: '
            WordDatePicker -Date '2026-09-01' -Alias 'PilotReviewDate' -Tag 'pilot-review-date'
        }
    }
}
