using System.Text;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        // These functions operate on the address text stored in a field. No
        // directory, profile or mail system is consulted.
        private static string? AddressPart(string function, string address, string name, ReportScope scope, CancellationToken token) {
            scope.SpendWork(1L + address.Length);
            if (address.Length > MaxCharacters) throw StringTooLong(name);
            bool path = function == "EXCHGETPATH";
            address = address.Trim();
            if (address.Length == 0 && path) return "UNKNOWN ADDRESS";
            if (path && address.StartsWith("DDA:", StringComparison.OrdinalIgnoreCase)) return address.Substring(4);
            if (address.Length == 0 || address.IndexOfAny(['\\', '"']) >= 0) throw OutOfRange(name);

            bool slash = address[0] == '/';
            char separator = slash ? '/' : ';';
            int offset = slash ? 1 : 0;
            string? found = null;
            int first = -1, last = -1;
            var units = new StringBuilder();
            bool withinOrganization = false;

            while (offset < address.Length) {
                token.ThrowIfCancellationRequested();
                int end = address.IndexOf(separator, offset);
                if (end < 0) end = address.Length;
                int equals = address.IndexOf('=', offset, end - offset);
                if (equals <= offset) throw OutOfRange(name);
                string part = address.Substring(offset, equals - offset).Trim().ToUpperInvariant();
                string value = address.Substring(equals + 1, end - equals - 1).Trim();
                if (slash) {
                    if (part == "CN") {
                        if (first < 0) first = offset;
                        last = offset;
                    }
                    if (function switch {
                        "EXCHGETID" => part == "CN",
                        "EXCHGETSITE" => part == "OU",
                        "EXCHGETORGANIZATION" => part == "O",
                        _ => false
                    }) found = value;
                } else {
                    if (part == "P") withinOrganization = true;
                    if (part == "O") withinOrganization = false;
                    if (path && withinOrganization && part.StartsWith("OU", StringComparison.Ordinal)
                        && part.Skip(2).All(ch => ch is >= '0' and <= '9')) {
                        if (units.Length > 0) units.Append("; ");
                        units.Append(address.Substring(offset, end - offset).Trim());
                        if (units.Length > MaxCharacters) throw StringTooLong(name);
                    }
                    if (function switch {
                        "EXCHGETID" => part is "DDA:SMTP" or "DDA:MS",
                        "EXCHGETSITE" => part == "O",
                        "EXCHGETORGANIZATION" => part == "P",
                        _ => false
                    }) found ??= value;
                }
                offset = end + 1;
            }

            if (!path) return found ?? throw OutOfRange(name);
            if (!slash) return units.Length == 0 ? null : units.ToString();
            if (first < 0) throw OutOfRange(name);
            return first == last ? null : address.Substring(first, last - first - 1).Trim();
        }
    }
}
