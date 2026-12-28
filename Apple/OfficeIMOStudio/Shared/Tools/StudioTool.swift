import SwiftUI

/// Everything the app can start before a document is open, for the start screens and the tools gallery. A tool that
/// works on a PDF asks for one first and then runs in that document's window.
enum StudioTool: String, CaseIterable, Identifiable {
    case convert, combine, scan, images, exportPDF, makeSearchable, compress, blank, templates, projectSchedules, sample
    case markup, fillForm, sign, signWithCertificate, verifySignatures
    case organize, split, crop, pageSize, headerFooter, watermark, bates
    case cleanForSharing, password, redact, flatten
    case compare, standard, health

    enum Group: CaseIterable, Identifiable {
        case create, sign, organize, protect, check

        var id: Self { self }

        var title: LocalizedStringResource {
            switch self {
            case .create: "Create and Convert"
            case .sign: "Fill, Sign and Mark Up"
            case .organize: "Organize Pages"
            case .protect: "Protect"
            case .check: "Check"
            }
        }

        var color: Color {
            switch self {
            case .create: .blue
            case .sign: .purple
            case .organize: .teal
            case .protect: .red
            case .check: .green
            }
        }

        @MainActor var tools: [StudioTool] {
            StudioTool.allCases.filter { $0.group == self && $0.isAvailable }
        }
    }

    var id: Self { self }

    var group: Group {
        switch self {
        case .convert, .combine, .scan, .images, .exportPDF, .makeSearchable, .compress, .blank, .templates, .projectSchedules, .sample: .create
        case .markup, .fillForm, .sign, .signWithCertificate, .verifySignatures: .sign
        case .organize, .split, .crop, .pageSize, .headerFooter, .watermark, .bates: .organize
        case .cleanForSharing, .password, .redact, .flatten: .protect
        case .compare, .standard, .health: .check
        }
    }

    /// Whether the tool works on a PDF the user chooses, rather than making a document itself.
    var needsDocument: Bool {
        switch self {
        case .convert, .combine, .scan, .images, .blank, .templates, .projectSchedules, .sample, .cleanForSharing: false
        default: true
        }
    }

    /// The document camera is on iPhone and iPad only; the Mac scans through File ▸ Import from iPhone or iPad.
    @MainActor var isAvailable: Bool {
        guard self == .scan else { return true }
        #if os(iOS)
        return ScanSources.isCameraAvailable
        #else
        return false
        #endif
    }

    var title: LocalizedStringResource {
        switch self {
        case .convert: "Convert"
        case .combine: "Combine Files"
        case .scan: "Scan Document"
        case .images: "PDF from Images"
        case .exportPDF: "Export from PDF"
        case .makeSearchable: "Make PDF Searchable"
        case .compress: "Compress PDF"
        case .blank: "New Blank PDF"
        case .templates: "Document Templates"
        case .projectSchedules: "Project Schedules"
        case .sample: "Try a Sample PDF"
        case .markup: "Markup"
        case .fillForm: "Fill Form"
        case .sign: "Add Signature"
        case .signWithCertificate: "Sign with Certificate"
        case .verifySignatures: "Verify Signatures"
        case .organize: "Organize Pages"
        case .split: "Split Document"
        case .crop: "Crop Pages"
        case .pageSize: "Page Size"
        case .headerFooter: "Header and Footer"
        case .watermark: "Watermark"
        case .bates: "Bates Numbering"
        case .cleanForSharing: "Clean Before Sharing"
        case .password: "Protect with Password"
        case .redact: "Redact"
        case .flatten: "Flatten"
        case .compare: "Compare Documents"
        case .standard: "Check Standard"
        case .health: "Document Health"
        }
    }

    var detail: LocalizedStringResource {
        switch self {
        case .convert: "Between PDF, Word, Excel, PowerPoint and more"
        case .combine: "PDFs, images and documents into one PDF"
        case .scan: "Paper into a searchable PDF"
        case .images: "One page for each photo or image"
        case .exportPDF: "Page images, pictures, text and more"
        case .makeSearchable: "Recognize the text in scanned pages"
        case .compress: "Make a PDF smaller to send or store"
        case .blank: "Start with an empty page"
        case .templates: "Invoices, letters, budgets and more to fill in"
        case .projectSchedules: "View and rename tasks in Microsoft Project files"
        case .sample: "A form to fill in, sign and mark up"
        case .markup: "Draw, highlight and add notes"
        case .fillForm: "Fill in the fields of a PDF form"
        case .sign: "Draw your signature and place it on a page"
        case .signWithCertificate: "Show who signed and that nothing changed since"
        case .verifySignatures: "See who signed a PDF and whether it changed"
        case .organize: "Reorder, rotate, add and delete pages"
        case .split: "Make several PDFs from one"
        case .crop: "Trim the edges of pages"
        case .pageSize: "Change the paper size, such as US Letter to A4"
        case .headerFooter: "Add page numbers, dates and titles"
        case .watermark: "Put text such as DRAFT across pages"
        case .bates: "Number the pages of legal documents"
        case .cleanForSharing: "Remove names, comments and hidden data from a copy"
        case .password: "Ask for a password to open the PDF"
        case .redact: "Remove text and areas permanently"
        case .flatten: "Make forms and markup part of the page"
        case .compare: "See what changed between two PDFs"
        case .standard: "Check for PDF/A, PDF/UA and PDF/X"
        case .health: "Find and repair problems in a PDF"
        }
    }

    var systemImage: String {
        switch self {
        case .convert: "arrow.triangle.2.circlepath.doc.on.clipboard"
        case .combine: "doc.on.doc"
        case .scan: "doc.viewfinder"
        case .images: "photo.on.rectangle"
        case .exportPDF: "square.and.arrow.up.on.square"
        case .makeSearchable: "text.viewfinder"
        case .compress: "arrow.down.right.and.arrow.up.left"
        case .blank: "doc.badge.plus"
        case .templates: "doc.text.image"
        case .projectSchedules: "calendar.badge.clock"
        case .sample: "sparkles"
        case .markup: "pencil.tip.crop.circle"
        case .fillForm: "rectangle.and.pencil.and.ellipsis"
        case .sign: "signature"
        case .signWithCertificate: "checkmark.seal.text.page"
        case .verifySignatures: "list.bullet.rectangle"
        case .organize: "square.grid.2x2"
        case .split: "square.split.1x2"
        case .crop: "crop"
        case .pageSize: "arrow.up.left.and.arrow.down.right"
        case .headerFooter: "textformat.123"
        case .watermark: "drop"
        case .bates: "number"
        case .cleanForSharing: "eraser"
        case .password: "lock"
        case .redact: "rectangle.fill.badge.xmark"
        case .flatten: "square.stack.3d.down.forward"
        case .compare: "rectangle.split.2x1"
        case .standard: "checkmark.seal"
        case .health: "stethoscope"
        }
    }

    func matches(_ query: String) -> Bool {
        query.isEmpty || String(localized: title).localizedStandardContains(query) || String(localized: detail).localizedStandardContains(query)
    }
}

/// Kept out of StudioAccessibilityID, which the capture tests compile without the app's own types.
extension StudioAccessibilityID {
    static func tool(_ tool: StudioTool) -> String { "studio.tool.\(tool.rawValue)" }
}
