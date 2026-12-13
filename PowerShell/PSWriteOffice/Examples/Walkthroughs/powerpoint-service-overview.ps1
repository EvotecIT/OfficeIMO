New-OfficePowerPoint -Path .\service-overview.pptx -Theme Modern -Purpose 'service handover' {
    PowerPointSlide -Title 'A service the next team can own' -Subtitle 'Ownership, support and the first-week handover' -Eyebrow 'Northwind Operations'
    PowerPointSlide -Title 'Make responsibility visible' -Subtitle 'Three roles share the service' -Eyebrow 'Northwind Operations' {
        PowerPointCard 'Service owner' -Items 'Sets priorities', 'Accepts the service', 'Reviews outcomes'
        PowerPointCard 'Operations' -Items 'Runs the service', 'Coordinates incidents', 'Maintains the runbook'
        PowerPointCard 'Engineering' -Items 'Resolves defects', 'Ships improvements', 'Supports recovery'
        Set-OfficePowerPointNotes 'Name a person for each role before the handover starts.'
    }
    PowerPointSlide -Title 'The first-week handover' -Subtitle 'Four steps, one each working day' -Eyebrow 'Northwind Operations' {
        PowerPointStep 'Monday' -Text 'Walk through the support queue together.'
        PowerPointStep 'Tuesday' -Text 'Exercise one recovery procedure.'
        PowerPointStep 'Wednesday' -Text 'Confirm alert ownership and escalation.'
        PowerPointStep 'Thursday' -Text 'Agree the first service review date.'
        Set-OfficePowerPointNotes 'Keep Friday free for questions that came up during the week.'
    }
}
