Import-Module PSWriteOffice -ErrorAction Stop

$Path = Join-Path $PSScriptRoot 'Example-WordLinksAndProperties.docx'

New-OfficeWord -Path $Path {
    Set-OfficeWordDocumentProperty -Title 'Links and Properties Demo' -Author 'PSWriteOffice' -CustomProperty @{ ReleaseNumber = 7 }

    WordParagraph {
        WordText 'Visit '
        WordText -Text 'Example.org' -Link 'https://example.org'  -Tooltip 'External reference'
        WordText ' or jump to the '
        WordText -Text 'Summary' -LinkBookmark 'Summary'
        WordText '.'
    }

    WordParagraph {
        WordText 'Summary section'
        WordBookmark -Name 'Summary'
    }
}

$links = Get-OfficeWordHyperlink -Path $Path
$properties = Get-OfficeWordDocumentProperty -Path $Path

$links | Format-Table Text, Uri, Anchor, Tooltip
$properties | Sort-Object Kind, Name | Format-Table Name, Kind, Value, CustomPropertyType
