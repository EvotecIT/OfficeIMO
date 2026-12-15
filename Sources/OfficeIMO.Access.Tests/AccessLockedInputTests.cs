using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace OfficeIMO.Access.Tests {
    public sealed class AccessLockedInputTests {
        // A process started while a database is open inherits its descriptor for a moment, as this duplicate does.
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void ClosingADatabaseReleasesItsLockWhileAnotherProcessStillHoldsTheDescriptor(bool writing) {
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return;
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".accdb");
            try {
                using (var document = AccessDocument.Create()) {
                    document.Tables.Add("Items").Columns.Add("Id", AccessDataType.Int32);
                    document.Save(path);
                }
                var input = (AccessLockedInput)AccessDocument.OpenRegularInput(path, default, writing);
                // A reader blocks a writer and a writer blocks a reader.
                Assert.Throws<IOException>(() => AccessDocument.OpenRegularInput(path, default, writing: !writing).Dispose());
                using var inherited = new SafeFileHandle((IntPtr)Duplicate(input.Handle), ownsHandle: true);
                Assert.False(inherited.IsInvalid);
                input.Dispose();
                AccessDocument.OpenRegularInput(path, default, writing: true).Dispose();
                using var reopened = AccessDocument.Load(path);
                Assert.Equal("Items", Assert.Single(reopened.Tables).Name);
            } finally { File.Delete(path); }
        }

        [DllImport("libc", EntryPoint = "dup", SetLastError = true)]
        private static extern int Duplicate(SafeFileHandle handle);
    }
}
