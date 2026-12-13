using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessLockedInputTests {
        // A process started while a database is open inherits its descriptor for a moment, as this duplicate does.
        [Fact]
        public void ClosingADatabaseReleasesItsLockWhileAnotherProcessStillHoldsTheDescriptor() {
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return;
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".accdb");
            try {
                using (var document = AccessDocument.Create()) {
                    document.Tables.Add("Items").Columns.Add("Id", AccessDataType.Int32);
                    document.Save(path);
                }
                var input = (AccessLockedInput)AccessDocument.OpenRegularInput(path, default, writing: true);
                Assert.Throws<IOException>(() => AccessDocument.Load(path));
                using var inherited = new SafeFileHandle((IntPtr)Duplicate(input.Handle), ownsHandle: true);
                Assert.False(inherited.IsInvalid);
                input.Dispose();
                using var reopened = AccessDocument.Load(path);
                Assert.Equal("Items", Assert.Single(reopened.Tables).Name);
            } finally { File.Delete(path); }
        }

        [DllImport("libc", EntryPoint = "dup", SetLastError = true)]
        private static extern int Duplicate(SafeFileHandle handle);
    }
}
