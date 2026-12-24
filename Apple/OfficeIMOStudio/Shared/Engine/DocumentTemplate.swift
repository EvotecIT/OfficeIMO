import Foundation
import OfficeIMOStudioEngine

/// A blank Office document to start from. The raw value is the engine's name for the template.
enum DocumentTemplate: String, CaseIterable, Identifiable, Sendable {
    case invoice = "Invoice", quote = "Quote", letter = "Letter", cv = "Cv", minutes = "Minutes", projectReport = "ProjectReport"
    case timesheet = "Timesheet", budget = "Budget", expenseClaim = "ExpenseClaim", slideDeck = "SlideDeck"

    var id: Self { self }

    var fileExtension: String {
        switch self {
        case .timesheet, .budget, .expenseClaim: "xlsx"
        case .slideDeck: "pptx"
        default: "docx"
        }
    }

    var format: String {
        switch self {
        case .timesheet, .budget, .expenseClaim: "Excel"
        case .slideDeck: "PowerPoint"
        default: "Word"
        }
    }

    var title: LocalizedStringResource {
        switch self {
        case .invoice: "Invoice"
        case .quote: "Quote"
        case .letter: "Letter"
        case .cv: "CV"
        case .minutes: "Meeting minutes"
        case .projectReport: "Project report"
        case .timesheet: "Timesheet"
        case .budget: "Budget"
        case .expenseClaim: "Expense claim"
        case .slideDeck: "Slide deck"
        }
    }

    var detail: LocalizedStringResource {
        switch self {
        case .invoice: "Items, tax, total and payment details"
        case .quote: "Priced items, terms and a place to sign"
        case .letter: "A business letter with your contact details"
        case .cv: "Profile, experience, education and skills"
        case .minutes: "Topics, decisions and who does what by when"
        case .projectReport: "Status, milestones, risks and decisions needed"
        case .timesheet: "Hours for each project, added up against a target"
        case .budget: "Planned and actual amounts, and what is left"
        case .expenseClaim: "Receipts, money paid in advance and what to repay"
        case .slideDeck: "Five slides: title, points, options, numbers and next steps"
        }
    }

    var systemImage: String {
        switch self {
        case .invoice: "doc.text"
        case .quote: "signature"
        case .letter: "envelope"
        case .cv: "person.text.rectangle"
        case .minutes: "person.2"
        case .projectReport: "flag"
        case .timesheet: "clock"
        case .budget: "chart.bar"
        case .expenseClaim: "creditcard"
        case .slideDeck: "rectangle.on.rectangle"
        }
    }

    /// Builds the blank document.
    func create() async throws -> Data {
        let name = rawValue
        let cancellation = officeimo_cancellation_create()
        defer { officeimo_cancellation_free(cancellation) }
        return try await withTaskCancellationHandler {
            try await Engine.run {
                var output: UnsafeMutablePointer<UInt8>?
                var count = 0
                var error: UnsafeMutablePointer<CChar>?
                try check(officeimo_template_create(name, cancellation, &output, &count, &error), error)
                guard let output else { throw CocoaError(.fileWriteUnknown) }
                defer { officeimo_free(output) }
                return Data(bytes: output, count: count)
            }
        } onCancel: {
            officeimo_cancellation_cancel(cancellation)
        }
    }
}
