$stages = [ordered]@{
    'Before arrival' = @(
        [pscustomobject]@{ Task = 'Equipment and access'; Owner = 'IT';         Status = 'Ready' }
        [pscustomobject]@{ Task = 'Welcome schedule';     Owner = 'Manager';    Status = 'Ready' }
        [pscustomobject]@{ Task = 'Buddy introduction';   Owner = 'Team buddy'; Status = 'Planned' }
    )
    'Day one' = @(
        [pscustomobject]@{ Task = 'Workspace and safety tour'; Owner = 'Facilities'; Status = 'Planned' }
        [pscustomobject]@{ Task = 'Role and expectations';     Owner = 'Manager';    Status = 'Planned' }
        [pscustomobject]@{ Task = 'First service walkthrough'; Owner = 'Team buddy'; Status = 'Planned' }
    )
    'By the end of week one' = @(
        [pscustomobject]@{ Task = 'Complete a supported task';     Owner = 'Employee'; Status = 'Planned' }
        [pscustomobject]@{ Task = 'Review questions and blockers'; Owner = 'Manager';  Status = 'Planned' }
    )
}

New-OfficeWord -Path .\onboarding-checklist.docx -Theme Modern {
    Set-OfficeWordPageSetup -PageSize A4
    Set-OfficeWordDocumentProperty -Name Title -Value 'A good first week'
    WordFooter {
        WordParagraph {
            WordTabStop 16cm -Alignment Right
            WordText "A good first week`tPage "
            WordField Page
            WordText ' of '
            WordField NumPages
        }
    }

    WordParagraph 'A good first week' -Style Title
    WordParagraph 'Onboarding plan for Customer Operations' -Style Subtitle
    WordParagraph 'Welcome to the team, Leon. Morgan Chen is your buddy for the first month. This plan shows who prepares each step and where it stands.'

    foreach ($stage in $stages.GetEnumerator()) {
        WordHeading $stage.Key -Level 1
        $table = WordTable $stage.Value -Style ListTable6ColorfulAccent1 -Layout AutoFitToWindow -PassThru
        $table | Get-OfficeWordTableCell | ForEach-Object Paragraphs |
            Set-OfficeWordParagraph -SpacingBefore 4 -SpacingAfter 4
    }
}
