$path = '.\PowerPoint-Sections-And-Notes.pptx'

$presentation = New-OfficePowerPoint -Path $path
$cover = Add-OfficePowerPointSlide -Document $presentation -PassThru
Set-OfficePowerPointSlide -Slide $cover -Title 'Service review'
Set-OfficePowerPointNotes -Slide $cover -Text 'Introduce the reporting period and desired decision.'

$evidence = Add-OfficePowerPointSlide -Document $presentation -PassThru
Set-OfficePowerPointSlide -Slide $evidence -Title 'Evidence'
Add-OfficePowerPointTextBox -Slide $evidence -Text 'Availability remained above 99.9%.' -Left 80 -Top 150 -Width 650 -Height 70
Set-OfficePowerPointNotes -Slide $evidence -Text 'Pause for questions before moving to actions.'

Add-OfficePowerPointSection -Document $presentation -Name 'Briefing' -Slide 1
Add-OfficePowerPointSection -Document $presentation -Name 'Evidence' -Slide 2
$presentation | Save-OfficePowerPoint
$presentation | Close-OfficePowerPoint
