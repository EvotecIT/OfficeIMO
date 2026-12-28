import Foundation

/// Running a tool in an open document, for the Tools menus and for tools started before the document was open.
extension DocumentSession {
    func canStart(_ tool: StudioTool) -> Bool {
        switch tool {
        case .markup, .sign: canEditAnnotations
        case .fillForm: canFillForms
        case .signWithCertificate: canSignWithCertificate
        case .verifySignatures, .compress, .standard, .health: canCheck
        case .compare: canCompare
        // A document that denies copying says so when the export is asked for.
        case .exportPDF: isReady
        case .makeSearchable: canMakeSearchable
        // The page list itself says which changes a document allows.
        case .organize: isReady
        case .split: canSplit
        case .crop: canCrop
        case .pageSize: canResize
        case .headerFooter, .watermark, .bates: canStampPages
        case .password: canChangeSecurity
        case .redact: canRedact
        case .flatten: canFlattenForms || canFlattenMarkup
        case .convert, .combine, .scan, .images, .blank, .templates, .projectSchedules, .sample, .cleanForSharing: false
        }
    }

    func start(_ tool: StudioTool) {
        guard canStart(tool) else { return }
        switch tool {
        case .markup: task = .markup
        case .fillForm: Task { await startFillingForm() }
        case .sign:
            task = .read
            if let signature = SignatureStore.shared.signatures.last { beginSigning(with: signature) } else { isCreatingSignature = true }
        case .signWithCertificate: securitySheet = .sign
        case .verifySignatures: structureSheet = .signatures
        case .exportPDF:
            if canCopyContent { structureSheet = .export } else { explainDeniedCopying(String(localized: tool.title)) }
        case .makeSearchable: makeSearchable()
        case .compress: structureSheet = .compress
        case .organize: task = .pages
        case .split: structureSheet = .split
        case .crop: structureSheet = .crop
        case .pageSize: structureSheet = .pageSize
        case .headerFooter: structureSheet = .headerFooter
        case .watermark: structureSheet = .watermark
        case .bates: structureSheet = .bates
        case .password: securitySheet = .protect
        case .redact: structureSheet = .redact
        case .flatten: structureSheet = .flatten
        case .compare: isComparing = true
        case .standard: structureSheet = .standard
        case .health: structureSheet = .health
        case .convert, .combine, .scan, .images, .blank, .templates, .projectSchedules, .sample, .cleanForSharing: break
        }
    }

    enum ToolReadiness { case waiting, ready, failed }

    /// Whether a requested tool can start. A tool waits for a running operation, such as restoring recovered changes, as
    /// the commands are disabled meanwhile.
    var toolReadiness: ToolReadiness {
        if case .failed = state { return .failed }
        return isReady && !isWorking ? .ready : .waiting
    }

    /// Runs the tool this document was opened for, or says why it can't.
    func startRequested(_ tool: StudioTool) async {
        // Which tools a document allows is read from its structure.
        await loadStructure()
        // The window was closed meanwhile.
        guard !Task.isCancelled else { return }
        if canStart(tool) {
            start(tool)
        } else if tool == .fillForm {
            explainMissingFields()
        } else {
            noticeTitle = String(localized: tool.title)
            notice = String(localized: "This tool can’t be used on this PDF. The PDF may be protected or signed, or it has content OfficeIMO can’t rewrite safely.")
        }
    }

    /// Shows the first page with a field to fill in, as a form may start with pages of instructions.
    private func startFillingForm() async {
        guard let engine else { return }
        let opened = revision
        let choices = taskChoices
        for page in 1...max(pageCount, 1) {
            // Choosing another task while a long form is read takes precedence.
            guard let form = try? await engine.formFields(page: page), revision == opened, taskChoices == choices, isReady else { return }
            if form.fields.contains(where: \.isFillable) {
                // Marked areas aren't saved anywhere else, so only the person who marked them can drop them.
                guard redactionAreas?.isEmpty != false else {
                    noticeTitle = String(localized: StudioTool.fillForm.title)
                    notice = String(localized: "This PDF has areas marked for redaction. Choose Redact or Cancel for them first, then fill in the form.")
                    return
                }
                // Each of these takes the taps and drags that filling a field needs.
                endEditingForm()
                redactionAreas = nil
                pendingSignature = nil
                task = .read
                if page != currentPage { show(page: page) }
                transientNotice = String(localized: "Choose a field to fill it in.")
                return
            }
            // Every page reports the names of the whole form, so a document without one needs no further reading.
            if form.allNames?.isEmpty == true { break }
        }
        explainMissingFields()
    }

    private func explainMissingFields() {
        noticeTitle = String(localized: StudioTool.fillForm.title)
        notice = String(localized: "This PDF has no form fields that can be filled in.")
    }
}
