$repository = 'https://github.com/EvotecIT/OfficeIMO'
$resources = @(
    , @((New-OfficePdfTableCell 'Source repository' -Link $repository -Color '#3E63DD' -Underline Single), 'Browse code, examples and package READMEs.')
    , @((New-OfficePdfTableCell 'Published releases' -Link "$repository/releases" -Color '#3E63DD' -Underline Single), 'Read release notes and inspect release assets.')
    , @((New-OfficePdfTableCell 'Issue tracker' -Link "$repository/issues" -Color '#3E63DD' -Underline Single), 'Search known problems before filing a reproducible report.')
)

New-OfficePdf -Path .\reading-list.pdf -Theme Modern {
    Set-OfficePdfDocumentProperty -Title 'Document automation reading list'
    Set-OfficePdfFooter 'Page {page} of {pages}' -Alignment Center

    PdfHeading 'Document automation reading list'
    PdfText 'A compact PDF reference for a team starting a document-generation workflow.' -Size 12 -Color '#3E63DD'

    PdfHeading 'Start with a runnable example' -Level 2
    PdfParagraph {
        PdfText 'Open the '
        PdfText 'OfficeIMO examples directory' -Link "$repository/tree/master/Sources/OfficeIMO.Examples" -Color '#3E63DD' -Underline Single
        PdfText ' and choose a format close to your intended output. Keep the generated file alongside its input data.'
    }

    PdfHeading 'Keep these references close' -Level 2
    PdfTable $resources -TableStyle Report -Header 'Resource', 'Use it for' -ColumnWeight 1, 2.4

    PdfHeading 'When reporting a problem' -Level 2
    PdfList -Items @(
        'Include the smallest input that reproduces the issue.'
        'State the package version, target framework and operating system.'
        'Describe the expected result and attach a safe sample of the actual output.'
    )
    PdfParagraph 'Every underlined name in this guide opens the page it describes.'
}
