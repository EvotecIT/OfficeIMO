$settings = @(
    [pscustomobject]@{ 'Version 1' = 'outputPath'; 'Version 2' = 'delivery.folder';   Meaning = 'Destination for generated files' }
    [pscustomobject]@{ 'Version 1' = 'filePrefix'; 'Version 2' = 'delivery.prefix';   Meaning = 'Prefix applied to each report' }
    [pscustomobject]@{ 'Version 1' = 'overwrite';  'Version 2' = 'delivery.conflict'; Meaning = 'Use replace or fail explicitly' }
)

New-OfficeMarkdown -Path .\migration-guide.md {
    MarkdownHeading 'Configuration migration guide' -Level 1
    MarkdownParagraph 'Move a report job from separate output settings to a named delivery block.'
    MarkdownParagraph 'Before you start, back up the configuration and use a temporary output folder for the first run.'

    MarkdownHeading 'Map the settings' -Level 2
    MarkdownTable $settings

    MarkdownHeading 'Before' -Level 2
    MarkdownCode -Language json -Text @'
{
  "outputPath": "./reports",
  "filePrefix": "weekly-",
  "overwrite": false
}
'@

    MarkdownHeading 'After' -Level 2
    MarkdownCode -Language json -Text @'
{
  "delivery": {
    "folder": "./reports",
    "prefix": "weekly-",
    "conflict": "fail"
  }
}
'@

    MarkdownHeading 'Verify the migration' -Level 2
    MarkdownList @(
        'Run once with a small known input.'
        'Compare filenames, row counts and totals with the previous job.'
        'Repeat the run to confirm the chosen conflict behavior.'
        'Keep the original configuration until the scheduled run succeeds.'
    )
}
