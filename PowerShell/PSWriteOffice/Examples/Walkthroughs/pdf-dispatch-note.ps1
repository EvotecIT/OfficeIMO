$items = @(
    [pscustomobject]@{ Item = 'Laptop workstation';   Reference = 'NW-LT-14'; Quantity = 8; Package = 'Cartons 1–4' }
    [pscustomobject]@{ Item = 'USB-C docking station'; Reference = 'NW-DK-02'; Quantity = 8; Package = 'Carton 5' }
    [pscustomobject]@{ Item = '27-inch monitor';      Reference = 'NW-MN-27'; Quantity = 8; Package = 'Cartons 6–13' }
)
$muted = '#667085'

New-OfficePdf -Path .\dispatch-note.pdf -Theme Modern {
    Set-OfficePdfDocumentProperty -Title 'Dispatch note DN-2026-0418'
    Set-OfficePdfFooter 'Page {page} of {pages}' -Alignment Center

    PdfHeading 'Dispatch note'
    PdfParagraph {
        PdfText 'DN-2026-0418' -Bold
        PdfText ' · Northwind equipment services'
    }

    PdfHeading 'Deliver to' -Level 2
    PdfParagraph "Northwind Delivery Centre`nReceiving desk, Building B`nScheduled delivery: 18 September 2026"
    PdfTable $items -TableStyle Report -ColumnWeight 3, 2, 1.2, 1.8
    PdfPanel {
        PdfText "Receiving instructions`n" -Bold
        PdfText 'Check all 13 cartons against this note. Record visible damage before accepting the shipment.'
    }

    PdfHeading 'Receipt' -Level 2
    PdfRow -Gap 24 {
        PdfColumn -Weight 2 {
            PdfSpacer -Height 28
            PdfHorizontalRule -StrokeWidth 0.75 -StrokeColor $muted -SpacingBefore 0 -SpacingAfter 3
            PdfParagraph 'Received by' -Color $muted
        }
        PdfColumn -Weight 1 {
            PdfSpacer -Height 28
            PdfHorizontalRule -StrokeWidth 0.75 -StrokeColor $muted -SpacingBefore 0 -SpacingAfter 3
            PdfParagraph 'Date' -Color $muted
        }
    }
    PdfText 'Northwind Equipment Services · dispatch@northwind.example · +45 00 00 00 00' -Size 9 -Color $muted
}
