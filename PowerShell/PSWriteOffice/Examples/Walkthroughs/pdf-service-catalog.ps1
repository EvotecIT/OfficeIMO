$packages = @(
    @{ Name = 'Essentials'; Promise = 'Keep the service running.'; BestFor = 'Best for a stable service with a small support queue.'
       Includes = 'Named support contact', 'Monthly health summary', 'Documented escalation path' }
    @{ Name = 'Improvement'; Promise = 'Reduce repeated problems.'; BestFor = 'Best for a service with recurring issues and a clear owner.'
       Includes = 'Everything in Essentials', 'Quarterly backlog review', 'One improvement workshop' }
    @{ Name = 'Transition'; Promise = 'Prepare a confident handover.'; BestFor = 'Best for a new service moving into regular operations.'
       Includes = 'Readiness assessment', 'Recovery walkthrough', 'Receiving-team training' }
)

New-OfficePdf -Path .\service-catalog.pdf -Theme Modern -Size 10 {
    Set-OfficePdfDocumentProperty -Title 'Northwind service catalog'
    Set-OfficePdfFooter 'Page {page} of {pages}' -Alignment Center

    PdfHeading 'Choose the support you need'
    PdfText 'Northwind · Service catalog' -Size 9 -Color '#667085'
    PdfText 'Three support packages, each with its scope and handover agreed before work starts.' -Size 12 -Color '#3E63DD'

    PdfRow -Gap 18 {
        foreach ($package in $packages) {
            PdfColumn {
                PdfHeading $package.Name -Level 2
                PdfText $package.Promise -Bold
                PdfList -Items $package.Includes
            }
        }
    }
    # The notes sit in their own row, so they line up even when the lists above differ in length.
    PdfRow -Gap 18 {
        foreach ($package in $packages) { PdfColumn { PdfPanel $package.BestFor } }
    }

    PdfHeading 'Before choosing' -Level 2
    PdfParagraph 'Confirm the service owner, support hours, and expected response process. Your account lead prepares a written offer from these choices.'
}
