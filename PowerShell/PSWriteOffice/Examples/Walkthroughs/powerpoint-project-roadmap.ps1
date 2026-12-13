$checkpoints = @(
    [pscustomobject]@{ Checkpoint = 'Pilot ready'; Evidence = 'Support and recovery walkthrough'; 'Decision owner' = 'Operations' }
    [pscustomobject]@{ Checkpoint = 'Pilot complete'; Evidence = 'Observed request outcomes'; 'Decision owner' = 'Product' }
    [pscustomobject]@{ Checkpoint = 'Service accepted'; Evidence = 'Named owner and runbook'; 'Decision owner' = 'Service owner' }
)

New-OfficePowerPoint -Path .\project-roadmap.pptx -Theme Modern -Purpose 'project roadmap' {
    PowerPointSlide -Title 'From pilot to everyday service' -Subtitle 'Roadmap, October to December 2026' -Eyebrow 'Customer portal' {
        PowerPointStep 'Prepare' -Text 'Agree the scope, name the owners and set up support.'
        PowerPointStep 'Prove' -Text 'Run the pilot, exercise recovery and collect feedback.'
        PowerPointStep 'Expand' -Text 'Invite more teams, review the measures and hand over ownership.'
        Set-OfficePowerPointNotes 'Each phase starts only when the checkpoint before it is accepted.'
    }
    PowerPointSlide -Title 'Advance on evidence' -Subtitle 'Three checkpoints, each with one decision owner' -Eyebrow 'Customer portal' {
        PowerPointTable $checkpoints
        Set-OfficePowerPointNotes 'Ask each decision owner to confirm the evidence they need.'
    }
}
