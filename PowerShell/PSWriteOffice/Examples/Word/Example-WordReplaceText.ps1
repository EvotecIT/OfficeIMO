Import-Module PSWriteOffice -ErrorAction Stop
$Path = Join-Path $PSScriptRoot 'Example-WordReplaceText.docx'

New-OfficeWord -Path $Path {
    WordParagraph {
        WordText 'FY24 status is ready for review.'
        WordText -Text 'Portal FY24' -Link 'https://old.example.com/FY24' -Tooltip 'FY24 portal'
    }

    WordParagraph {
        WordText -Text 'Jump to FY24 summary' -LinkBookmark 'FY24Summary' -Tooltip 'FY24 section'
    }

    WordParagraph {
        WordText 'Summary'
        WordBookmark -Name 'FY24Summary'
    }
}

Update-OfficeWordText -Path $Path -Pattern 'FY24' -Replacement 'FY25' -IncludeHyperlinkUri -IncludeHyperlinkAnchor -IncludeHyperlinkTooltip

Get-Item $Path
