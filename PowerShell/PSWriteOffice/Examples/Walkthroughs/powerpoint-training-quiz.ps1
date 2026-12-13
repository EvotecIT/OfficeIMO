New-OfficePowerPoint -Path .\training-quiz.pptx -Theme Modern -Purpose 'training workshop' {
    PowerPointSlide -Title 'What should happen first?' -Subtitle 'A shared service is unavailable. Discuss for 60 seconds.' -Eyebrow 'Incident training' {
        PowerPointCard 'Restart everything' -Text 'Bring every component back up and see what still fails.'
        PowerPointCard 'Confirm impact' -Text 'Find out who is affected and name the incident owner.'
        PowerPointCard 'Wait for reports' -Text 'Hold until more users describe the same problem.'
        Set-OfficePowerPointNotes 'Take one argument for each answer before moving on.'
    }
    PowerPointSlide -Title 'Answer 2: confirm impact first' -Subtitle 'One owner coordinates the response' -Eyebrow 'Incident training' {
        PowerPointStep 'Scope' -Text 'Identify who and what is affected.'
        PowerPointStep 'Record' -Text 'Note the time and the observed symptoms.'
        PowerPointStep 'Check' -Text 'Choose the next check before making changes.'
        Set-OfficePowerPointNotes 'Restarting first destroys evidence. Waiting leaves users without an update.'
    }
    PowerPointSlide -Title 'Put it into practice' -Subtitle 'Five minutes, with a recent example from your own service' -Eyebrow 'Incident training' {
        PowerPointList 'Who would take ownership?', 'Where would you record the impact?', 'How would the team communicate updates?'
        Set-OfficePowerPointNotes 'Ask two teams to share their answers.'
    }
}
