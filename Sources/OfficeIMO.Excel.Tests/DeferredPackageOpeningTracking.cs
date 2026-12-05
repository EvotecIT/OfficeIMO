using System.Runtime.CompilerServices;
using OfficeIMO.Excel;

namespace OfficeIMO.Tests {
    internal static class DeferredPackageOpeningTracking {
        // The suite checks which members open a deferred package, so it records every opening.
#pragma warning disable CA2255 // A test assembly sets up its own diagnostics.
        [ModuleInitializer]
        internal static void Enable() => ExcelDocument.TrackDeferredPackageOpenings = true;
#pragma warning restore CA2255
    }
}

#if NETFRAMEWORK
namespace System.Runtime.CompilerServices {
    [AttributeUsage(AttributeTargets.Method, Inherited = false)]
    internal sealed class ModuleInitializerAttribute : Attribute { }
}
#endif
