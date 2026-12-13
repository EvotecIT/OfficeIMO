$pipeline = @(
    [pscustomobject]@{ Stage = 'Qualified'; Value = 180 }
    [pscustomobject]@{ Stage = 'Discovery'; Value = 145 }
    [pscustomobject]@{ Stage = 'Proposal'; Value = 96 }
    [pscustomobject]@{ Stage = 'Negotiation'; Value = 52 }
)

New-OfficePowerPoint -Path .\sales-pipeline.pptx -Theme Modern -Purpose 'sales pipeline review' {
    PowerPointSlide -Title 'Sales pipeline: where to focus next' -Subtitle 'Open opportunities by stage, EUR thousands, 14 September 2026' -Eyebrow 'Weekly sales review' {
        PowerPointChart -InputObject $pipeline -Category Stage -Value Value -Type ColumnClustered
        Set-OfficePowerPointNotes 'Each opportunity appears in one stage. These are open values, not a revenue forecast.'
    }
    PowerPointSlide -Title 'Move the right conversations forward' -Subtitle 'Actions for this week' -Eyebrow 'Weekly sales review' {
        PowerPointStep 'Qualify' -Text 'Validate need and timing. Account team.'
        PowerPointStep 'Unblock' -Text 'Resolve proposal questions. Solution lead.'
        PowerPointStep 'Confirm' -Text 'Record the next decision date. Opportunity owner.'
        Set-OfficePowerPointNotes 'Agree one action for each open proposal before the meeting ends.'
    }
}
