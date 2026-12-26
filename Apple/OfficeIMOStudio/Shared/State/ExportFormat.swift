/// The formats supported by the document export sheet and native engine.
enum ExportFormat: String, CaseIterable, Identifiable, Sendable {
    case word, excel, powerpoint, html, text, markdown, json, pageImages, images

    var id: Self { self }
}
