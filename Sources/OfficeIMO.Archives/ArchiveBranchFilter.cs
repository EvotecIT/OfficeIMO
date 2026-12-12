namespace OfficeIMO.Archives;

/// <summary>Instruction set for an optional size-preserving branch transform.</summary>
public enum ArchiveBranchFilter {
    /// <summary>Leave the input unchanged.</summary>
    None = 0,
    // Filter values follow the XZ filter ID registry.
    /// <summary>x86 CALL and JMP (BCJ).</summary>
    X86 = 4,
    /// <summary>Big-endian PowerPC.</summary>
    PowerPC = 5,
    /// <summary>Itanium instruction bundles.</summary>
    IA64 = 6,
    /// <summary>ARM A32.</summary>
    Arm = 7,
    /// <summary>ARM Thumb.</summary>
    ArmThumb = 8,
    /// <summary>Big-endian SPARC.</summary>
    Sparc = 9,
    /// <summary>ARM A64.</summary>
    Arm64 = 10,
    /// <summary>RISC-V JAL and AUIPC pairs.</summary>
    RiscV = 11
}
