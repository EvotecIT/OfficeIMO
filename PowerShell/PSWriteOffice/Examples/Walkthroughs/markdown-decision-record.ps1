$alternatives = @(
    [pscustomobject]@{ Alternative = 'PDF only';                 'Reason not selected' = 'Insufficient context for reproducing the report' }
    [pscustomobject]@{ Alternative = 'Live dashboard link only'; 'Reason not selected' = 'The underlying data can change after review' }
    [pscustomobject]@{ Alternative = 'Full database export';     'Reason not selected' = 'Unnecessary volume and unrelated information' }
)

New-OfficeMarkdown -Path .\decision-record.md {
    MarkdownHeading 'ADR-007: Keep report inputs with the output' -Level 1
    MarkdownParagraph 'Accepted on 14 September 2026 by the reporting team.'

    MarkdownHeading 'Context' -Level 2
    MarkdownParagraph 'A generated PDF is easy to share, but reviewers also need to understand which data and configuration produced it.'

    MarkdownHeading 'Decision' -Level 2
    MarkdownParagraph 'Deliver the report, its structured input snapshot, and a small manifest as one versioned bundle.'
    MarkdownCode -Language text -Text @'
report-bundle/
  report.pdf
  input.json
  manifest.json
'@

    MarkdownHeading 'Alternatives considered' -Level 2
    MarkdownTable $alternatives

    MarkdownHeading 'Consequences' -Level 2
    MarkdownList @(
        'The input snapshot must contain only the fields used by the report.'
        'The manifest records the generator version and file hashes.'
        'Retention rules apply to the whole bundle.'
    )

    MarkdownHeading 'Revisit when' -Level 2
    MarkdownParagraph 'The report contains data that cannot be retained, or the generation volume makes the bundle impractical.'
}
