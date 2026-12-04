#if NET8_0_OR_GREATER
using System.Security.AccessControl;
using System.Security.Principal;

namespace OfficeIMO.OneNote.Tests;

public sealed class NotebookDirectoryPermissionsTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DirectoryPublicationRetainsUnixPermissions(bool existingDestination) {
        if (OperatingSystem.IsWindows()) return;

        string parent = Path.Combine(Path.GetTempPath(), "OfficeIMO-OneNote-Permissions-" + Guid.NewGuid().ToString("N"));
        string destination = Path.Combine(parent, "Notebook");
        string normalDirectory = Path.Combine(parent, "Normal");
        bool inheritsSetGroup = existingDestination && OperatingSystem.IsLinux();
        try {
            Directory.CreateDirectory(normalDirectory);
            UnixFileMode expected = File.GetUnixFileMode(normalDirectory);
            if (existingDestination) {
                Directory.CreateDirectory(destination);
                expected = UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute |
                    UnixFileMode.GroupRead | UnixFileMode.GroupWrite | UnixFileMode.GroupExecute;
                if (inheritsSetGroup) expected |= UnixFileMode.SetGroup;
                File.SetUnixFileMode(destination, expected);
            }

            var notebook = new OneNoteNotebook();
            notebook.SectionGroups.Add(new OneNoteSectionGroup { Name = "Group" });
            OneNoteNotebookWriter.Write(notebook, destination);

            Assert.Equal(expected, File.GetUnixFileMode(destination));
            if (inheritsSetGroup) {
                UnixFileMode groupMode = File.GetUnixFileMode(Path.Combine(destination, "Group"));
                Assert.True((groupMode & UnixFileMode.SetGroup) != 0);
            }
            Assert.True(OneNoteNotebookReader.Read(destination).IsContentComplete);
        } finally {
            if (Directory.Exists(parent)) Directory.Delete(parent, recursive: true);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DirectoryPublicationUsesExistingWindowsDaclForCreationAndInheritance(bool allowContentCreation) {
        if (!OperatingSystem.IsWindows()) return;

        string parent = Path.Combine(Path.GetTempPath(), "OfficeIMO-OneNote-Permissions-" + Guid.NewGuid().ToString("N"));
        string destination = Path.Combine(parent, "Notebook");
        try {
            DirectoryInfo directory = Directory.CreateDirectory(destination);
            DirectorySecurity permissions = directory.GetAccessControl();
            permissions.SetAccessRuleProtection(isProtected: true, preserveInheritance: false);
            using WindowsIdentity identity = WindowsIdentity.GetCurrent();
            permissions.AddAccessRule(new FileSystemAccessRule(identity.User!, FileSystemRights.FullControl,
                InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
            if (!allowContentCreation) {
                permissions.AddAccessRule(new FileSystemAccessRule(identity.User!,
                    FileSystemRights.CreateFiles | FileSystemRights.CreateDirectories, AccessControlType.Deny));
            }
            directory.SetAccessControl(permissions);
            string expected = directory.GetAccessControl().GetSecurityDescriptorSddlForm(AccessControlSections.Access);
            if (!allowContentCreation) {
                Assert.Throws<UnauthorizedAccessException>(() => OneNoteNotebookWriter.Write(new OneNoteNotebook(), destination));
                Assert.Equal(expected, directory.GetAccessControl().GetSecurityDescriptorSddlForm(AccessControlSections.Access));
                Assert.Empty(directory.EnumerateFileSystemInfos());
                Assert.Equal(destination, Assert.Single(Directory.EnumerateFileSystemEntries(parent)));
                return;
            }

            var parentInfo = new DirectoryInfo(parent);
            DirectorySecurity parentPermissions = parentInfo.GetAccessControl();
            parentPermissions.AddAccessRule(new FileSystemAccessRule(identity.User!,
                FileSystemRights.CreateFiles | FileSystemRights.CreateDirectories, AccessControlType.Deny));
            parentInfo.SetAccessControl(parentPermissions);
            Assert.Throws<UnauthorizedAccessException>(() => Directory.CreateDirectory(Path.Combine(parent, "DeniedSibling")));

            string control = Path.Combine(destination, "AccessControlProbe.tmp");
            File.WriteAllBytes(control, Array.Empty<byte>());
            string expectedFile = new FileInfo(control).GetAccessControl().GetSecurityDescriptorSddlForm(AccessControlSections.Access);
            File.Delete(control);

            OneNoteNotebookWriter.Write(new OneNoteNotebook(), destination);

            Assert.Equal(expected, directory.GetAccessControl().GetSecurityDescriptorSddlForm(AccessControlSections.Access));
            Assert.Equal(expectedFile, new FileInfo(Path.Combine(destination, "Open Notebook.onetoc2"))
                .GetAccessControl().GetSecurityDescriptorSddlForm(AccessControlSections.Access));
            Assert.True(OneNoteNotebookReader.Read(destination).IsContentComplete);
        } finally {
            if (Directory.Exists(parent)) Directory.Delete(parent, recursive: true);
        }
    }
}
#endif
