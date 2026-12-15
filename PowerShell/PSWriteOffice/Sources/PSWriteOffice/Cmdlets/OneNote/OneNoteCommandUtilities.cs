using OfficeIMO.OneNote;

namespace PSWriteOffice.Cmdlets.OneNote;

internal static class OneNoteCommandUtilities
{
    internal static object Read(string path, OneNoteLoadOptions? options)
    {
        var extension = Path.GetExtension(path);
        if (extension.Equals(".one", StringComparison.OrdinalIgnoreCase))
        {
            return OneNoteSection.Load(path, options);
        }

        if (extension.Equals(".onetoc2", StringComparison.OrdinalIgnoreCase) || extension.Equals(".onepkg", StringComparison.OrdinalIgnoreCase))
        {
            return OneNoteNotebook.Load(path, options);
        }

        throw new InvalidDataException("OneNote input must use the .one, .onetoc2, or .onepkg extension.");
    }
}
