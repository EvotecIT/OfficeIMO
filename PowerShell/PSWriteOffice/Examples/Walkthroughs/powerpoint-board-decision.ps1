New-OfficePowerPoint -Path .\board-decision.pptx -Theme Modern -Purpose 'investment decision' {
    PowerPointSlide -Title 'Choose the next service investment' -Subtitle 'Northwind board, September 2026' -Eyebrow 'Governance review' {
        PowerPointCard 'Keep current' -Items 'No new spend', 'Manual triage continues', 'Review in three months'
        PowerPointCard 'Improve intake' -Items 'Recommended option', 'EUR 4,800 one-off cost', 'Reversible first step'
        PowerPointCard 'Replace platform' -Items 'Larger investment', 'Procurement required', 'Longer lead time'
        Set-OfficePowerPointNotes 'Explain the assumptions behind each estimate before asking for a choice.'
    }
    PowerPointSlide -Title 'Approve a six-week pilot' -Subtitle 'The decision we need today' -Eyebrow 'Governance review' {
        PowerPointKpi 'EUR 4,800' -Label 'pilot budget'
        PowerPointKpi '6 weeks' -Label 'until the review'
        PowerPointKpi '70' -Label 'requests a month reassigned by hand today'
        Set-OfficePowerPointNotes 'Record the approval, its conditions and the named sponsor in the minutes.'
    }
}
