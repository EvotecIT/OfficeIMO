using System.Runtime.InteropServices;
#if NET8_0_OR_GREATER
using System.Runtime.Versioning;
#endif

namespace OfficeIMO.Workflows;

#if NET8_0_OR_GREATER
[SupportedOSPlatform("windows")]
#endif
internal static partial class WindowsPdfPrinter {
    private const string TcpPortKey = @"SYSTEM\CurrentControlSet\Control\Print\Monitors\Standard TCP/IP Port\Ports\";

    /// <summary>Printer URIs at which a queue's device may answer IPP, most secure first; none for file printers and local ports.</summary>
    internal static IReadOnlyList<Uri> FindDeviceUris(string printerName, CancellationToken token) {
        PrinterDetails printer = FindPrinter(printerName, token);
        if (printer.Info.RequiresOutputFile) return [];
        string? tcpHost = printer.PortName.Split(',').Select(port => port.Trim()).Where(port => port.Length is > 0 and < 200)
            .Select(port => ReadMachineString(TcpPortKey + port, "HostName") ?? ReadMachineString(TcpPortKey + port, "IPAddress"))
            .FirstOrDefault(host => !string.IsNullOrWhiteSpace(host));
        return WindowsPrinterAddress.Candidates(printer.PortName, printer.Location, tcpHost);
    }

    /// <summary>Reads a string value under HKEY_LOCAL_MACHINE, or null when it is missing or not a string.</summary>
    private static string? ReadMachineString(string key, string value) {
        uint bytes = 0;
        if (Registry.RegGetValue(Registry.LocalMachine, key, value, Registry.StringOnly, IntPtr.Zero, IntPtr.Zero, ref bytes) != 0 || bytes is < 2 or > 4096) return null;
        IntPtr buffer = Marshal.AllocHGlobal((int)bytes);
        try {
            if (Registry.RegGetValue(Registry.LocalMachine, key, value, Registry.StringOnly, IntPtr.Zero, buffer, ref bytes) != 0) return null;
            return Marshal.PtrToStringUni(buffer, (int)bytes / 2).TrimEnd('\0');
        } finally { Marshal.FreeHGlobal(buffer); }
    }

    private static class Registry {
        internal static readonly IntPtr LocalMachine = new(unchecked((int)0x80000002));
        internal const uint StringOnly = 0x00000002; // RRF_RT_REG_SZ

        [DllImport("advapi32.dll", EntryPoint = "RegGetValueW", CharSet = CharSet.Unicode)]
        internal static extern int RegGetValue(IntPtr key, string subKey, string value, uint flags, IntPtr type, IntPtr data, ref uint bytes);
    }
}
