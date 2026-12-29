using OfficeIMO.Drawing;
using OfficeIMO.Legacy;

namespace OfficeIMO.Visio {
    /// <summary>Controls resource limits and package inspection when loading Visio documents into memory.</summary>
    /// <remarks>
    /// <see cref="VisioDocument.Load(string, VisioLoadOptions?, System.Threading.CancellationToken)"/> reads Open XML packages
    /// (<c>.vsdx</c>, <c>.vssx</c>, <c>.vstx</c> and macro-enabled forms), Visio 2003 XML (<c>.vdx</c>, <c>.vsx</c>, <c>.vtx</c>)
    /// and the cached model of Visio 2003–2010 binary files (<c>.vsd</c>, <c>.vss</c>, <c>.vst</c>). What a legacy source could not
    /// carry into the model reaches <see cref="OnReport"/>.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioLoadOptions {
        /// <summary>Creates bounded options that reject active, embedded, and externally linked package content.</summary>
        public static VisioLoadOptions UntrustedDefaults => new VisioLoadOptions {
            PackageSecurity = OfficePackageSecurityOptions.UntrustedDefaults,
            Limits = new VisioLoadLimits {
                MaxLegacyXmlCharacters = 30_000_000, MaxPackageXmlCharacters = 30_000_000, MaxLegacyXmlElements = 1_000_000
            }
        };

        /// <summary>Default for <see cref="MaxInputBytes"/>: 512 MiB.</summary>
        public static long DefaultMaxInputBytes => 512L * 1024L * 1024L;

        /// <summary>Maximum source bytes a load buffers or reads. Default: 512 MiB. Must be positive.</summary>
        public long MaxInputBytes { get; set; } = DefaultMaxInputBytes;

        /// <summary>Resource budgets applied while parsing Visio sources.</summary>
        public VisioLoadLimits Limits { get; set; } = new VisioLoadLimits();

        /// <summary>
        /// Optional Office package resource limits and active-content policies. Without them, a package that unpacks to more than
        /// 1 GiB and more than 200 times its size is refused.
        /// </summary>
        public OfficePackageSecurityOptions? PackageSecurity { get; set; }

        /// <summary>
        /// Gets or sets the family a Visio 2003 XML or binary source is imported as, or null for the family its file extension names
        /// (a drawing for a stream). Legacy XML carries no reliable drawing/template marker. Open XML packages name their own family.
        /// </summary>
        public VisioPackageType? PackageType { get; set; }

        /// <summary>
        /// Receives what the load could not carry over from the source. It runs once for each load, also when nothing was lost.
        /// A Visio 2003 XML load reports a <see cref="VisioXmlConversionReport"/>, a binary load a <see cref="LegacyImportReport"/>.
        /// </summary>
        public Action<OfficeConversionReport>? OnReport { get; set; }
    }

    /// <summary>Resource budgets applied while loading Visio documents. Limits must be positive; a nullable limit set to null is not enforced.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioLoadLimits {
        /// <summary>Maximum characters in a legacy XML document. Default: 256 Mi.</summary>
        public long MaxLegacyXmlCharacters { get; set; } = VisioDocument.DefaultMaxXmlCharacters;
        /// <summary>Maximum characters in each VSDX content XML part. Default: 256 Mi.</summary>
        public long MaxPackageXmlCharacters { get; set; } = VisioDocument.DefaultMaxXmlCharacters;
        /// <summary>Maximum legacy XML nesting depth, enforced before materialization.</summary>
        public int MaxLegacyXmlDepth { get; set; } = 128;
        /// <summary>Maximum legacy XML elements and cumulative attributes, enforced before materialization. Default: 10 million.</summary>
        public int MaxLegacyXmlElements { get; set; } = 10_000_000;

        /// <summary>Source bytes, compound streams, records, projected items and text budgets for binary VSD, VSS and VST sources.</summary>
        public LegacyImportLimits LegacyBinary { get; set; } = new();

        /// <summary>Maximum cumulative bytes decoded from distinct native streams of a binary source. Default: 128 MiB.</summary>
        public int MaxLegacyBinaryDecompressedBytes { get; set; } = 128 * 1024 * 1024;

        /// <summary>Maximum pointer and reconstructed shape nesting depth of a binary source, from 1 to 100. Default: 64.</summary>
        public int MaxLegacyBinaryDepth { get; set; } = 64;
    }
}
