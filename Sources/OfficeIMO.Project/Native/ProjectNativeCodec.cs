using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project;

internal static partial class ProjectNativeCodec {
    internal static bool IsCompound(byte[] bytes) => bytes.Length >= 8 && bytes[0] == 0xd0 && bytes[1] == 0xcf && bytes[2] == 0x11 && bytes[3] == 0xe0
        && bytes[4] == 0xa1 && bytes[5] == 0xb1 && bytes[6] == 0x1a && bytes[7] == 0xe1;

    private static (OfficeCompoundFile File, ProjectNativeInfo Info, Dictionary<uint, ProjectNativeValue> Properties)
        ReadContainer(byte[] bytes, ProjectLoadOptions options, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        OfficeCompoundFile? file;
        try {
            if (!OfficeCompoundFileReader.TryRead(bytes, CompoundOptions(options), token, out file, out var error) || file == null)
                throw new InvalidDataException("MPP compound container: " + error);
        } catch (OfficeCompoundStreamLimitExceededException exception) { throw CompoundLimit(exception); }
        token.ThrowIfCancellationRequested();
        return ReadMetadata(file, token);
    }

    private static OfficeCompoundReadOptions CompoundOptions(ProjectLoadOptions options) =>
        new(options.MaxCompoundEntries, options.MaxCompoundStreams, options.MaxInputBytes, options.MaxInputBytes, preserveResourceLimits: true);

    private static Exception CompoundLimit(OfficeCompoundStreamLimitExceededException exception) {
        // The input is within its byte limit here, so a container whose streams are larger declares damaged sizes.
        string? limitName = OfficeInspectionLimit.CompoundOption(exception,
            nameof(ProjectLoadOptions.MaxCompoundEntries), nameof(ProjectLoadOptions.MaxCompoundStreams));
        return limitName == null
            ? new InvalidDataException("MPP compound container: " + exception.Message, exception)
            : OfficeInspectionLimit.Exceeded(OfficeLimitOwners.Project, limitName, exception.MaximumValue, exception);
    }

    internal static ProjectNativeInfo InspectContainer(Stream input, ProjectLoadOptions options, CancellationToken token) {
        try { return InspectContainerCore(input, options, token); }
        catch (OfficeCompoundStreamLimitExceededException exception) { throw CompoundLimit(exception); }
    }

    private static ProjectNativeInfo InspectContainerCore(Stream input, ProjectLoadOptions options, CancellationToken token) {
        using var session = new OfficeCompoundFileReader.ReadSession(input, CompoundOptions(options), true, token);
        session.ValidateAllocation();
        if (session.HasInvalidDirectoryTree)
            throw new InvalidDataException("Invalid Project compound directory.");
        var paths = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var e in session.Entries) {
            if (!e.IsStream || e.IsFallback) continue;
            if (paths.ContainsKey(e.Path)) throw new InvalidDataException("Ambiguous Project compound stream.");
            paths.Add(e.Path, e.Path);
        }
        var profile = ProjectNativeProfile.Detect(paths.ContainsKey);
        var metadata = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        foreach (var path in new[] { profile.Header, profile.Properties, "\u0001CompObj" }) {
            if (!paths.TryGetValue(path, out string? exact)) continue;
            using var stream = session.OpenStream(exact);
            metadata.Add(path, OfficeStreamReader.ReadAllBytes(stream, token, options.MaxInputBytes));
        }
        return ReadMetadata(new OfficeCompoundFile(metadata, session.Entries, session.RootEntry), token, session).Info;
    }

    private static (OfficeCompoundFile File, ProjectNativeInfo Info, Dictionary<uint, ProjectNativeValue> Properties)
        ReadMetadata(OfficeCompoundFile file, CancellationToken token, OfficeCompoundFileReader.ReadSession? session = null) {
        var profile = ProjectNativeProfile.Detect(file);
        var headerBytes = file.Streams[profile.Header];
        var propertyBytes = file.Streams[profile.Properties];
        var header = ProjectNativeProperties.Read(headerBytes, token);
        foreach (uint key in new[] { 0x35400000u, 0x35400001u }) {
            if (header.TryGetValue(key, out var protection) && protection.Copy().Any(b => b != 0))
                throw new NotSupportedException("Protected MPP input is not qualified. Remove protection in the producing application before inspection.");
        }
        var properties = ProjectNativeProperties.Read(propertyBytes, token, profile == ProjectNativeProfile.Mpp8);
        // Current Project writes a value of 14 when exporting a Props12/112 container.
        // Container generation comes from its stream identities, not this producer property alone.
        bool hasGeneration = properties.TryGetValue(0x35400016, out var generation);
        if (!hasGeneration && profile == ProjectNativeProfile.Mpp14 || hasGeneration &&
            generation.Int32() != profile.Version && !(profile == ProjectNativeProfile.Mpp12 && generation.Int32() == 14))
            throw new NotSupportedException("The native project property generation does not match its container.");
        var info = new ProjectNativeInfo(header.TryGetValue(0x35400010, out var producer) ? producer.Unicode() : null, file, session, token);
        return (file, info, properties);
    }

    internal static ProjectDocument Read(byte[] bytes, ProjectLoadOptions options, CancellationToken token) {
        var (file, info, properties) = ReadContainer(bytes, options, token);
        var profile = info.Profile;
        var document = ProjectDocument.CreateForRead();
        document.ReadDiagnosticLimit = options.MaxDiagnostics;
        try {
            document.NativeSource = new ProjectNativeSource(bytes, info);
            ReadSettings(document, properties);
            if (profile == ProjectNativeProfile.Mpp14)
                document.NativeSource.SchedulingProfileIssue = ProjectNativeSchedulingProfile.CheckProperties(properties);
            ReadMetadata(document, file, token);
            var fields = new Dictionary<uint, ProjectCustomFieldDefinition>();
            ReadCustomAliases(document, file, profile, fields, token);
            var nativeBudget = new ProjectNativeReadBudget(options.MaxNativeValues);
            if (profile == ProjectNativeProfile.Mpp14) ReadFieldMetadata(document, file, properties, fields, options, nativeBudget, token);
            var calendarTable = Table(file, profile, properties, "Cal", 0x16, options, nativeBudget, token);
            ReadCalendars(document, calendarTable, properties, options, token);
            var taskTable = Table(file, profile, properties, "Task", 0x14, options, nativeBudget, token);
            ReadTasks(document, taskTable, fields, options, token);
            if (taskTable.LegacyRetiredUids is { } tasks)
                foreach (int uid in tasks) document.ReserveUid<ProjectTask>(uid);
            var resourceTable = Table(file, profile, properties, "Rsc", 0x15, options, nativeBudget, token);
            ReadResources(document, resourceTable, fields, options, nativeBudget, token);
            bool inspectWeeklyAssignments = profile == ProjectNativeProfile.Mpp14 && !document.NativeSource.Info.IsTemplate
                && document.NativeSource.SchedulingProfileIssue == null;
            var assignmentTable = Table(file, profile, properties, "Assn", 0x17, options, nativeBudget, token);
            ReadAssignments(document, assignmentTable, options, token);
            if (assignmentTable.LegacyRetiredUids is { } assignments)
                foreach (int uid in assignments) document.ReserveUid<ProjectAssignment>(uid);
            ReadDependencies(document, Table(file, profile, properties, "Cons", 0x18, options, nativeBudget, token), token);
            if (profile == ProjectNativeProfile.Mpp14) ReadSubprojects(document, taskTable, properties, token);
            if (inspectWeeklyAssignments)
                document.NativeSource.WeeklyAssignmentProfileQualified = ProjectNativeSchedulingProfile.ReadWeeklyAssignments(document, assignmentTable, options, token);
            if (profile.Version >= 9 && !document.NativeSource.WeeklyAssignmentProfileQualified)
                ProjectNativeSchedulingProfile.ReadWorkIntervals(document, assignmentTable, options, token);
            if (profile.HasExtendedRecords) {
                for (int i = 0; i < document.BaselineSavedAt.Length; i++)
                    if (properties.TryGetValue(0x02401395u + (uint)i, out var saved) && saved.Length == 4)
                        document.BaselineSavedAt[i] = saved.Date();
                ProjectNativeSchedulingProfile.ReadBaselineCurves(document, taskTable, resourceTable, assignmentTable, options, token);
            }
            if (profile.HasExtendedRecords && document.NativeSource.CreatedByOfficeIMO) {
                document.Settings.ExternallyEdited = false;
                foreach (var task in document.AllTasks)
                    task.TotalSlackMinutes ??= ProjectNativeSchedulingProfile.DerivedTotalSlack(task, token);
            }
            if ((long)document.TaskIndex.Count + document.ResourceIndex.Count + document.CalendarIndex.Count + document.AssignmentIndex.Count > options.MaxEntities)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Project, nameof(ProjectLoadOptions.MaxEntities), options.MaxEntities, message: "Native combined entity budget exceeded.");
            Warn(document, "PROJECT_NATIVE_OPAQUE", "Source streams and unmodeled records are retained. Unchanged native save preserves the whole file; native edits and conversion require a separately qualified writer.", "/");
            Warn(document, "PROJECT_NATIVE_TIMEPHASED_PRESERVED", "Native curves, rates, custom fields and presentation records outside the supported profiles remain in source streams.", "/");
            document.FinishRead(options);
            document.NativeSource.Snapshot = ProjectModelSnapshot.Capture(document, token, native: true);
            document.NativeSource.ModelRevision = document.Revision;
            document.NativeSource.SchedulingProfileInspected = profile == ProjectNativeProfile.Mpp14;
            if (profile.HasExtendedRecords && options.AccessMode != OfficeDocumentAccessMode.ReadOnly)
                document.NativeSource.ReproducedFromDisk = ProjectNativeWriter.ReproducesPlan(document, token);
            return document;
        } catch { document.DisposeFailedRead(); throw; }
    }
    private static ProjectNativeTable Table(OfficeCompoundFile file, ProjectNativeProfile profile, Dictionary<uint, ProjectNativeValue> properties, string name, uint id,
        ProjectLoadOptions options, ProjectNativeReadBudget budget, CancellationToken token) {
        if (profile == ProjectNativeProfile.Mpp8) {
            if (!properties.TryGetValue(0x02000000 | (id - 0x13), out var descriptor)) throw new InvalidDataException("Missing legacy field table: " + name);
            return new ProjectNativeTable(file, "TBknd" + name, descriptor, checked(options.MaxEntities + 16), token, budget);
        }
        if (!properties.TryGetValue(0x03000000 | id, out var first)) throw new InvalidDataException("Missing field table: " + name);
        return new ProjectNativeTable(file, "TBknd" + name, first, properties.TryGetValue(0x00020000 | id, out var second) ? second : (ProjectNativeValue?)null,
            checked(options.MaxEntities + 16), token, profile, budget);
    }
    private static void Warn(ProjectDocument document, string code, string message, string location) => document.AddReadDiagnostic(ProjectDiagnostics.Create(code, OfficeDiagnosticSeverity.Warning, message, location));
    private static void CheckEntityBudget(ProjectDocument document, ProjectLoadOptions options) {
        if ((long)document.TaskIndex.Count + document.ResourceIndex.Count + document.CalendarIndex.Count + document.AssignmentIndex.Count >= options.MaxEntities)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Project, nameof(ProjectLoadOptions.MaxEntities), options.MaxEntities, message: "Native combined entity budget exceeded.");
    }
    private static ProjectWork? Work(ProjectNativeRecord record, uint id) {
        decimal? value = record.Number(id); return value.HasValue ? new ProjectWork(Math.Max(0m, value.Value) / 1000m) : (ProjectWork?)null;
    }
    internal static ProjectDuration? Duration(ProjectNativeRecord record, uint id, uint formatId, ProjectDocument document) {
        int? value = record.Integer(id);
        if (!value.HasValue) return null;
        int format = NormalizeDurationFormat(record.Integer(formatId)) ?? 7;
        bool estimated = (format & 32) != 0;
        format &= ~32;
        if (format < 3 || format > 12) throw new NotSupportedException("Unqualified native duration unit: " + format);
        var unit = (ProjectDurationUnit)((format - 3) / 2);
        bool elapsed = format % 2 == 0;
        return ProjectDuration.FromMinutes(value.Value / 10m, unit, elapsed, estimated, ProjectXmlValue.MinutesPerUnit(unit, elapsed, document));
    }

    // Both day encodings have the same unit and preserve the estimated flag.
    internal static int? NormalizeDurationFormat(int? format) => format switch {
        21 => 7,
        53 => 39,
        _ => format
    };

    private static void ReadSettings(ProjectDocument document, Dictionary<uint, ProjectNativeValue> values) {
        ProjectNativeValue? Get(uint id) => values.TryGetValue(id, out var value) ? value : (ProjectNativeValue?)null;
        document.Name = Get(0x02400008)?.Unicode();
        if (Get(0x02400029) is ProjectNativeValue identity)
            document.Guid = ProjectGuid(document, identity);
        document.Settings.StartDate = Get(0x02400002)?.Date(); document.Settings.FinishDate = Get(0x02400003)?.Date();
        var direction = Get(0x02400004);
        if (direction.HasValue) {
            if (direction.Value.Length != 2) throw new InvalidDataException("Native scheduling direction has an invalid width.");
            ushort value = direction.Value.UInt16();
            if (value > 1) throw new InvalidDataException("Native scheduling direction is invalid.");
            document.Settings.ScheduleFromStart = value == 1;
        } else document.Settings.ScheduleFromStart = null;
        if (document.NativeInfo!.Profile == ProjectNativeProfile.Mpp14 &&
            Get(ProjectNativeSchedulingProfile.CriticalSlackLimit) is ProjectNativeValue limit &&
            limit.Length == 4 && ProjectNativeSchedulingProfile.SupportsCriticalLimit(limit.Int32()))
            document.Settings.CriticalSlackLimitDays = limit.Int32();
        if (document.NativeInfo.Profile == ProjectNativeProfile.Mpp14 &&
            Get(ProjectNativeSchedulingProfile.MultipleCriticalPaths) is ProjectNativeValue paths &&
            paths.Length == 2 && paths.UInt16() <= 1)
            document.Settings.MultipleCriticalPaths = paths.UInt16() != 0;
        document.Settings.MinutesPerDay = Get(0x0240001d)?.Int32(); document.Settings.MinutesPerWeek = Get(0x0240001e)?.Int32();
        document.Settings.DaysPerMonth = Get(0x0240138f)?.UInt16();
        document.Settings.CurrencyCode = Get(0x024013bb)?.Unicode(); document.Settings.CurrencySymbol = Get(0x02400010)?.Unicode();
        document.Settings.CurrencyDigits = Get(0x02400012)?.UInt16();
        ProjectNativeValue? defaultStart = Get(0x0240001c), defaultFinish = Get(0x02400021);
        document.Settings.DefaultStartTime = defaultStart.HasValue ? TimeSpan.FromMinutes(defaultStart.Value.UInt16() / 10d) : null;
        document.Settings.DefaultFinishTime = defaultFinish.HasValue ? TimeSpan.FromMinutes(defaultFinish.Value.UInt16() / 10d) : null;
        document.Settings.StatusDate = Get(0x0240003e)?.Date();
    }

    // The identifier is optional, and some programs that write MPP 9 files leave other text in its place.
    private static Guid? ProjectGuid(ProjectDocument document, ProjectNativeValue identity) {
        if (document.NativeInfo!.Profile.Version > 9) {
            if (identity.Length == 16) return new Guid(identity.Copy());
        } else {
            try {
                if (Guid.TryParse(identity.Unicode(), out Guid parsed)) return parsed;
            } catch (Exception exception) when (exception is InvalidDataException or System.Text.DecoderFallbackException) {
                // Text that cannot be decoded is as unusable as text that is not an identifier.
            }
        }
        Warn(document, "PROJECT_NATIVE_PROJECT_GUID_UNREADABLE", "The project identifier stored in the file is not a valid GUID and was left out.", "/Project/Guid");
        document.NativeSource!.ProjectGuidOmitted = true;
        return null;
    }

    private static Guid? EntityGuid(ProjectDocument document, ProjectNativeRecord record, uint id, byte kind) {
        if (record.Value(id) is not ProjectNativeValue value) return null;
        if (value.Length != 16) {
            Warn(document, "PROJECT_NATIVE_ENTITY_GUID_UNREADABLE", "The identifier of a record is not a valid GUID and was left out.", $"/{kind switch { 1 => "Task", 2 => "Resource", 3 => "Assignment", _ => "Calendar" }}[UID={record.Uid}]/Guid");
            return null;
        }
        var guid = new Guid(value.Copy());
        return document.NativeSource!.GeneratedIdentitySeed is Guid seed
            && guid == ProjectNativeWriter.DeriveNativeGuid(seed, record.Uid, kind) ? null : guid;
    }
}
