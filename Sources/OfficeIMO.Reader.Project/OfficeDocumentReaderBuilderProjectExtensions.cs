namespace OfficeIMO.Reader.Project;

/// <summary>Registers read-only Microsoft Project extraction for modular readers.</summary>
public static class OfficeDocumentReaderBuilderProjectExtensions {
    /// <summary>Stable handler identifier.</summary>
    public const string HandlerId = "officeimo.reader.project";

    /// <summary>Adds bounded extraction of stored schedule data without recalculation.</summary>
    public static OfficeDocumentReaderBuilder AddProjectHandler(this OfficeDocumentReaderBuilder builder, bool replaceExisting = false) {
        ArgumentNullException.ThrowIfNull(builder);
        var extensions = new[] { ".mpp", ".mpt", ".mpx" };
        return builder.AddHandler(new ReaderHandlerRegistration {
            Id = HandlerId, Origin = ReaderHandlerOrigin.OfficeIMO, DisplayName = "Microsoft Project",
            Description = "Stored tasks, resources and assignments from Microsoft Project schedules.",
            Kind = ReaderInputKind.Project, Extensions = extensions,
            DefaultMaxInputBytes = global::OfficeIMO.Project.ProjectLoadOptions.UntrustedDefaults.MaxInputBytes,
            MaxInputBytesCeiling = global::OfficeIMO.Project.ProjectLoadOptions.UntrustedDefaults.MaxInputBytes,
            ExtensionValidationProbeStream = ProjectReaderAdapter.RecognizesMpx,
            ReadPath = ProjectReaderAdapter.Read,
            ReadStream = ProjectReaderAdapter.Read,
            FormatQualifications = extensions.Select(extension => new ReaderFormatQualification(
                extension, extension.Substring(1), ReaderFormatSupport.ReadConvert,
                extension == ".mpx" ? "MPX 4" : "Project generations 8, 9, 12 and 14",
                preservation: new[] { "Stored task hierarchy, dates, resources, assignment references and work" },
                limitations: new[] { "Selected columns only. No recalculation, layout, embedded content or protected files." },
                evidence: new[] { "Sources/OfficeIMO.Project/SUPPORT.md", "Sources/OfficeIMO.Reader.Tests/Reader.Project.Modular.cs" })).ToArray()
        }, replaceExisting);
    }
}
