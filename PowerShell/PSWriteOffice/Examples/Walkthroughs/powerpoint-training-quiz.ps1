New-OfficePowerPoint -Path .\training-quiz.pptx -Theme Modern -Purpose 'training workshop' {
    PowerPointSlide -Title 'What should happen first?' -Subtitle 'A shared service is unavailable. Discuss for 60 seconds.' -Eyebrow 'Incident training' {
        PowerPointCard 'Restart everything' -Items 'Bring every component back up', 'See what still fails', 'Tell users once it works again'
        PowerPointCard 'Confirm impact' -Items 'Find out who is affected', 'Name the incident owner', 'Write down the first observations'
        PowerPointCard 'Wait for reports' -Items 'Leave the service as it is', 'Count the tickets that arrive', 'Act when a pattern appears'
        Set-OfficePowerPointNotes 'Take one argument for each answer before moving on.'
    }
    PowerPointSlide -Title 'Answer 2: confirm impact first' -Subtitle 'One owner coordinates the response' -Eyebrow 'Incident training' {
        PowerPointStep 'Scope' -Text 'Identify who and what is affected.'
        PowerPointStep 'Record' -Text 'Note the time and the observed symptoms.'
        PowerPointStep 'Check' -Text 'Choose the next check before making changes.'
        Set-OfficePowerPointNotes 'Restarting first destroys evidence. Waiting leaves users without an update.'
    }
    PowerPointSlide -Title 'Put it into practice' -Subtitle 'Five minutes, with a recent example from your own service' -Eyebrow 'Incident training' {
        PowerPointColumn -Title 'Discuss' { PowerPointList 'Who would take ownership?', 'Where would you record the impact?', 'How would the team communicate updates?' }
        PowerPointColumn -Title 'Write down' { PowerPointList 'The owner and a deputy', 'The first message to users', 'The time of the next update' }
        Set-OfficePowerPointNotes 'Ask two teams to share their answers.'
    }
}
