namespace OfficeIMO.Access {
    /// <summary>Access file family; a native generation is selected separately.</summary>
    public enum AccessFileFormat {
        /// <summary>Jet database (.mdb).</summary>
        Mdb,
        /// <summary>ACE database (.accdb).</summary>
        Accdb
    }

    /// <summary>Physical generation declared by a database header. Detection does not imply codec support.</summary>
    public enum AccessFormatProfile {
        /// <summary>Unrecognized generation.</summary>
        Unknown,
        /// <summary>Jet 3, normally Access 97.</summary>
        Jet3,
        /// <summary>Jet 4, Access 2000–2003.</summary>
        Jet4,
        /// <summary>ACE generation introduced with Access 2007.</summary>
        Ace12,
        /// <summary>ACE generation introduced with Access 2010.</summary>
        Ace14,
        /// <summary>ACE generation introduced with Access 2016.</summary>
        Ace16,
        /// <summary>ACE generation introduced with Access 2019.</summary>
        Ace17
    }

    /// <summary>Native storage to include when building an editable application.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class AccessApplicationOptions {
        /// <summary>Default recovery budget for subsequent application edits. Inherits the source budget when omitted.</summary>
        public int? MaxRecoveryBytes { get; set; }

        /// <summary>Include an empty shared resource catalog for embedded images. Requires ACCDB.</summary>
        public bool IncludeSharedResources { get; set; }
    }

    /// <summary>Options for a new in-memory database model. Creation does not produce a native file.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class AccessCreateOptions : DocumentCreateOptions {
        /// <summary>Target file family. New ACCDB models select ACE 12; MDB models select Jet 4.</summary>
        public AccessFileFormat Format { get; set; } = AccessFileFormat.Accdb;
        /// <summary>Optional explicit generation. New models target Jet4 for MDB and Ace12 for ACCDB.</summary>
        public AccessFormatProfile? Profile { get; set; }
        /// <summary>
        /// Creation timestamp written to a new database header and system catalog. Null captures the local time once
        /// when the model is created. Supply the same explicit value for reproducible native creation.
        /// </summary>
        public DateTime? CreatedAt { get; set; }
        /// <summary>Optional inert AppTitle property for a newly created database. No startup action is authored.</summary>
        public string? DatabaseTitle { get; set; }
        internal void Validate() {
            if (CreatedAt.HasValue) {
                try { _ = CreatedAt.Value.ToOADate(); }
                catch (OverflowException exception) { throw new ArgumentOutOfRangeException(nameof(CreatedAt), exception.Message); }
            }
            if (DatabaseTitle != null && (DatabaseTitle.Length > 255 || DatabaseTitle.IndexOf('\0') >= 0)) throw new ArgumentException("DatabaseTitle must contain at most 255 non-null characters.", nameof(DatabaseTitle));
            if (!Enum.IsDefined(typeof(AccessFileFormat), Format)) throw new ArgumentOutOfRangeException(nameof(Format));
            if (Profile.HasValue && Profile.Value != (Format == AccessFileFormat.Mdb ? AccessFormatProfile.Jet4 : AccessFormatProfile.Ace12))
                throw new NotSupportedException("New Access models currently target Jet4 MDB or Ace12 ACCDB; the explicit profile must agree with that family.");
            if (!Enum.IsDefined(typeof(DocumentPersistenceMode), PersistenceMode)) throw new ArgumentOutOfRangeException(nameof(PersistenceMode));
            // Disposal persistence is separate from the qualified explicit Save contract.
            if (PersistenceMode != DocumentPersistenceMode.Explicit) throw new NotSupportedException("Access requires explicit persistence; use Save and AssessSave.");
        }
    }

    /// <summary>Bounded native inspection and document ownership options.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class AccessLoadOptions : DocumentLoadOptions {
        /// <summary>Default recovery budget for application edits, including the source, staged files and undo snapshots.</summary>
        public int MaxRecoveryBytes { get; set; } = 64 * 1024 * 1024;

        /// <summary>Decode qualified native catalogs and schema. Rows and long values remain lazy. False retains header-only inspection.</summary>
        public bool DecodeCatalog { get; set; } = true;
        /// <summary>Decode bounded application carriers, designers and VBA after the catalog. False retains their NotDecoded status while preserving the whole snapshot.</summary>
        public bool DecodeApplicationObjects { get; set; } = true;
        /// <summary>Optional case-insensitive user-table selection. Null loads every user-table definition.</summary>
        public IReadOnlyCollection<string>? TableNames { get; set; }
        /// <summary>Maximum bytes snapshotted from input, including a non-seekable stream.</summary>
        public long MaxInputBytes { get; set; } = 64L * 1024 * 1024;
        /// <summary>Maximum physical pages accepted before any catalog decoding.</summary>
        public int MaxPages { get; set; } = 16_384;
        /// <summary>Maximum catalog objects, including system and unknown objects.</summary>
        public int MaxCatalogObjects { get; set; } = 4096;
        /// <summary>Maximum total native bytes decoded as catalog, schema, property, query and application metadata, including repeated references and designer/macro parsing. The input snapshot is bounded separately.</summary>
        public int MaxMetadataBytes { get; set; } = 4 * 1024 * 1024;
        /// <summary>Maximum bytes materialized for a field or attachment.</summary>
        public int MaxValueBytes { get; set; } = 32 * 1024 * 1024;
        /// <summary>Maximum rows traversed by one reader, including complex-value scans.</summary>
        public long MaxRows { get; set; } = 1_000_000;
        /// <summary>Maximum links followed in a table-definition, overflow or long-value chain.</summary>
        public int MaxChainLength { get; set; } = 16_384;
        internal void Validate() {
            if (MaxInputBytes < 1 || MaxInputBytes > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(MaxInputBytes));
            ArgumentOutOfRangeException.ThrowIfLessThan(MaxPages, 1);
            ArgumentOutOfRangeException.ThrowIfLessThan(MaxRecoveryBytes, 1);
            ArgumentOutOfRangeException.ThrowIfLessThan(MaxCatalogObjects, 1);
            ArgumentOutOfRangeException.ThrowIfLessThan(MaxMetadataBytes, 63);
            ArgumentOutOfRangeException.ThrowIfLessThan(MaxValueBytes, 1);
            ArgumentOutOfRangeException.ThrowIfLessThan(MaxRows, 1);
            ArgumentOutOfRangeException.ThrowIfLessThan(MaxChainLength, 1);
            if (TableNames != null) foreach (string name in TableNames) AccessNamedObject.ValidateName(name);
            if (!Enum.IsDefined(typeof(DocumentAccessMode), AccessMode)) throw new ArgumentOutOfRangeException(nameof(AccessMode));
            if (!Enum.IsDefined(typeof(DocumentPersistenceMode), PersistenceMode)) throw new ArgumentOutOfRangeException(nameof(PersistenceMode));
            if (PackageSecurity != null) throw new NotSupportedException("Access databases are paged database files. PackageSecurity is not an Access protection policy.");
            OfficeIMO.Core.Internal.OfficeDocumentLifecycle.Validate(AccessMode, PersistenceMode, "Access document");
            if (PersistenceMode != DocumentPersistenceMode.Explicit) throw new NotSupportedException("Access requires explicit persistence; SaveOnDispose is unavailable.");
        }
    }

    /// <summary>Explicit save target and shared loss/conflict policy.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class AccessSaveOptions {
        /// <summary>Maximum complete native output size. Creation allocation and whole-file preservation reject larger output before destination I/O.</summary>
        public long MaxOutputBytes { get; set; } = 64L * 1024 * 1024;
        /// <summary>Null retains the document family, or uses a recognized destination extension.</summary>
        public AccessFileFormat? Format { get; set; }
        /// <summary>Optional explicit target generation. It must agree with the destination family.</summary>
        public AccessFormatProfile? Profile { get; set; }
        /// <summary>Allows a save that reports conversion loss. Unsupported codecs remain blocked either way. Default: false.</summary>
        public bool AllowLoss { get; set; }
        /// <summary>Require recognized form, report and control events to resolve before writing. Default is false.</summary>
        /// <remarks>Checks decoded named and embedded macros and supported private procedure declarations.
        /// Opaque designers, pending deltas and unverified expressions block this check. No code is run.</remarks>
        public bool RequireResolvedDesignerEvents { get; set; }
        /// <summary>Existing-file policy for a qualified writer.</summary>
        public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Fail;
        internal void Validate() {
            if (MaxOutputBytes < 4096 || MaxOutputBytes > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(MaxOutputBytes));
            if (Format.HasValue && !Enum.IsDefined(typeof(AccessFileFormat), Format.Value)) throw new ArgumentOutOfRangeException(nameof(Format));
            if (Profile.HasValue && (!Enum.IsDefined(typeof(AccessFormatProfile), Profile.Value) || Profile.Value == AccessFormatProfile.Unknown)) throw new ArgumentOutOfRangeException(nameof(Profile));
            OfficeIMO.Core.Internal.OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        }
    }
}
