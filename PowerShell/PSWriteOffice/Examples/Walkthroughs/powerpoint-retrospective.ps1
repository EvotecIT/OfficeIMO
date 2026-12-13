New-OfficePowerPoint -Path .\retrospective.pptx -Theme Modern -Purpose 'team retrospective' {
    PowerPointSlide -Title 'Pilot retrospective' -Subtitle 'What we want to keep, change and try' -Eyebrow 'Delivery team' {
        PowerPointCard 'Keep' -Items 'Short daily handovers', 'A visible owner for every queue'
        PowerPointCard 'Change' -Items 'Ambiguous access instructions', 'Decisions hidden in chat'
        PowerPointCard 'Try' -Items 'A first-day access check', 'One shared decision log'
        Set-OfficePowerPointNotes 'Ask for specific examples and keep process friction separate from blame.'
    }
    PowerPointSlide -Title 'Two experiments for the next pilot' -Subtitle 'Each has an owner and a review date' -Eyebrow 'Delivery team' {
        PowerPointCard 'First-day access check' -Text 'Every participant completes one representative request before the pilot starts. Platform owner, 2 October.'
        PowerPointCard 'Shared decision log' -Text 'Each open decision has an owner and a next date. Delivery lead, review on 16 October.'
        Set-OfficePowerPointNotes 'Agree the owners and review dates with the team before closing.'
    }
}
