$features = @(
    [pscustomobject]@{ Feature = 'Builder'; Status = 'Shipped' }
    [pscustomobject]@{ Feature = 'HTML renderer'; Status = 'Shipped' }
)

New-OfficeMarkdown -Path .\Release-notes.md {
    Add-OfficeMarkdownHeading -Level 1 -Text 'Release notes'
    Add-OfficeMarkdownParagraph -Text 'Typed Markdown builder, reader and HTML renderer.'
    Add-OfficeMarkdownTable -InputObject $features
}

Convert-OfficeDocument -Path .\Release-notes.md -OutputPath .\Release-notes.html
