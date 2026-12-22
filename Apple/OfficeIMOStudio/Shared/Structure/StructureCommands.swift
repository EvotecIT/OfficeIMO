import SwiftUI

/// The tools for a document, by what the user wants to do, for the Tools menu on the Mac and the toolbar's Tools button.
struct StructureCommands: View {
    let session: DocumentSession

    var body: some View {
        Menu("Fill & Sign", systemImage: "signature") {
            SignatureMenu(session: session)
            Button("Sign with Certificate…", systemImage: "checkmark.seal.text.page") { session.start(.signWithCertificate) }
                .disabled(!session.canStart(.signWithCertificate))
            Menu("Add Stamp", systemImage: "seal") {
                ForEach(StandardStamp.allCases) { stamp in
                    Button(stamp.title) { session.addStamp(stamp) }
                }
            }
            .disabled(!session.canEditAnnotations)
            EditFormMenu(session: session)
            Divider()
            Button("Verify Signatures…", systemImage: "list.bullet.rectangle") { session.start(.verifySignatures) }
                .disabled(!session.canStart(.verifySignatures))
        }
        Menu("Protect", systemImage: "lock") {
            Button("Protect with Password…", systemImage: "lock") { session.start(.password) }
                .disabled(!session.canStart(.password))
            if session.isEncrypted {
                Button("Remove Password…", systemImage: "lock.open") { session.securitySheet = .removePassword }
                    .disabled(!session.canChangeSecurity)
            }
            Divider()
            Button("Redact…", systemImage: "rectangle.fill.badge.xmark") { session.start(.redact) }
                .disabled(!session.canStart(.redact))
            Button("Mark Areas to Redact", systemImage: "rectangle.dashed") { session.beginMarkingRedactions() }
                .disabled(!session.canRedact || session.redactionAreas != nil)
            Button("Flatten…", systemImage: "square.stack.3d.down.forward") { session.start(.flatten) }
                .disabled(!session.canStart(.flatten))
        }
        Button("Convert to Word, Excel…", systemImage: "square.and.arrow.up.on.square") { session.start(.exportPDF) }
            .disabled(!session.canStart(.exportPDF))
        Button("Compress PDF…", systemImage: "arrow.down.right.and.arrow.up.left") { session.start(.compress) }
            .disabled(!session.canStart(.compress))
        Menu("Organize Pages", systemImage: "square.grid.2x2") {
            Button("Split Document…", systemImage: "square.split.1x2") { session.start(.split) }
                .disabled(!session.canStart(.split))
            Divider()
            Group {
                Button("Crop…", systemImage: "crop") { session.start(.crop) }
                    .disabled(!session.canStart(.crop))
                Button("Page Size…", systemImage: "arrow.up.left.and.arrow.down.right") { session.start(.pageSize) }
                    .disabled(!session.canStart(.pageSize))
                Button("Header and Footer…", systemImage: "textformat.123") { session.start(.headerFooter) }
                    .disabled(!session.canStart(.headerFooter))
                Button("Watermark…", systemImage: "drop") { session.start(.watermark) }
                    .disabled(!session.canStart(.watermark))
                Button("Bates Numbering…", systemImage: "number") { session.start(.bates) }
                    .disabled(!session.canStart(.bates))
            }
            .disabled(session.currentStructure == nil)
            Divider()
            Button("Add Bookmark", systemImage: "bookmark") { session.addBookmark() }
                .disabled(!session.canEditOutline)
            Button("Add Link…", systemImage: "link") { session.structureSheet = .link }
                .disabled(session.textSelection == nil || !session.canEditAnnotations)
        }
        Menu("Check", systemImage: "checkmark.seal") {
            Button("Make Searchable", systemImage: "text.viewfinder") { session.start(.makeSearchable) }
                .disabled(!session.canStart(.makeSearchable))
            Button("Compare Documents…", systemImage: "rectangle.split.2x1") { session.start(.compare) }
                .disabled(!session.canStart(.compare))
            Divider()
            Button("Check Standard…", systemImage: "checkmark.seal") { session.start(.standard) }
                .disabled(!session.canStart(.standard))
            Button("Document Health…", systemImage: "stethoscope") { session.start(.health) }
                .disabled(!session.canStart(.health))
        }
    }
}
