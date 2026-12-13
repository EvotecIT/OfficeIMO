$results = @(
    [pscustomobject]@{ Week = 'Week 1'; Baseline = 8; Pilot = 7.4 }
    [pscustomobject]@{ Week = 'Week 2'; Baseline = 8; Pilot = 6.2 }
    [pscustomobject]@{ Week = 'Week 3'; Baseline = 8; Pilot = 5.1 }
    [pscustomobject]@{ Week = 'Week 4'; Baseline = 8; Pilot = 4.6 }
)

New-OfficePowerPoint -Path .\results-briefing.pptx -Theme Modern -Purpose 'results briefing' {
    PowerPointSlide -Title 'Pilot results: faster first response' -Subtitle 'Median hours to first response, lower is better' -Eyebrow 'Support pilot' {
        PowerPointChart -InputObject $results -Category Week -Value Baseline, Pilot -Type ColumnClustered
        Set-OfficePowerPointNotes 'The baseline is the median of the eight weeks before the pilot, measured the same way.'
    }
    PowerPointSlide -Title 'What the pilot tells us' -Subtitle 'Four weeks of data, one support team' -Eyebrow 'Support pilot' {
        PowerPointCard 'Continue testing' -Text 'First response takes over 40% less time than the baseline. Check resolution quality before expanding the pilot.'
        PowerPointCard 'Keep the limits visible' -Text 'Four weeks is a short window. Review workload mix and staffing changes first.'
        Set-OfficePowerPointNotes 'Ask the service owner to agree the next observation window and the quality measure.'
    }
}
