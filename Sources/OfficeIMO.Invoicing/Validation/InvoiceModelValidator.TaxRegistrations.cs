using OfficeIMO.Entities.Internal;

namespace OfficeIMO.Invoicing;

public static partial class InvoiceModelValidator {
    private static bool HasTaxRegistration(InvoiceParty? party, string scheme) {
        InvoiceTaxRegistrationKind kind = scheme == InvoiceTaxRegistration.VatScheme
            ? InvoiceTaxRegistrationKind.Vat
            : InvoiceTaxRegistrationKind.Fiscal;
        return party?.TaxRegistrations.Any(registration => registration != null && registration.Kind == kind &&
            !string.IsNullOrWhiteSpace(registration.Identifier)) == true;
    }

    internal static void CheckRegistrations(InvoiceParty party, string path, InvoiceDiagnosticBuffer diagnostics) {
        for (int i = 0; i < party.TaxRegistrations.Count; i++) {
            var registration = party.TaxRegistrations[i];
            if (registration == null || string.IsNullOrWhiteSpace(registration.Identifier) || string.IsNullOrWhiteSpace(registration.SchemeId)) continue;
            string location = path + ".TaxRegistrations[" + i + "].Identifier";
            var scheme = RegistrationScheme(registration, party.Address?.CountryCode);
            if (scheme == null) {
                diagnostics.Add("INV-IDENTIFIER-UNKNOWN", "No registered tax scheme covers this identifier. Check it with the issuer.",
                    location, InvoiceDiagnosticSeverity.Warning);
            } else if (!scheme.IsValid(registration.Identifier)) {
                diagnostics.Add("INV-IDENTIFIER-INVALID", "The registration does not pass the local " + scheme.Id + " checks.",
                    location, InvoiceDiagnosticSeverity.Warning);
            }
        }
    }

    private static EntityScheme? RegistrationScheme(InvoiceTaxRegistration registration, string? country) {
        string id = registration.SchemeId;
        if (registration.Kind == InvoiceTaxRegistrationKind.Vat) {
            string value = registration.Identifier.Trim();
            var national = VatScheme(string.Equals(country, "GR", StringComparison.OrdinalIgnoreCase) ? "EL" : country);
            // A compact identifier permits one separator between its issuer letters.
            // Validate the original spelling so invalid separators are still rejected.
            int second = value.Length > 1 && EntityCharacters.IsSeparator(value[1]) ? 2 : 1;
            if (value.Length <= second || !EntityCharacters.IsLetter(EntityCharacters.Upper(value[0])) ||
                !EntityCharacters.IsLetter(EntityCharacters.Upper(value[second]))) return national;

            // A French national key can itself look like an issuer prefix. UK GD and HA
            // numbers also begin with letters. Let the schemes decide ambiguous cases.
            var issuer = VatScheme(string.Concat(value[0], value[second]));
            if (national == null || issuer == national || issuer?.IsValid(value) == true) return issuer;
            var status = national.Validate(value).Status;
            return status is EntityValidationStatus.Valid or EntityValidationStatus.NotAllocated or EntityValidationStatus.InvalidCheckDigit
                ? national : issuer;
        } else if (id.Equals("NIP", StringComparison.OrdinalIgnoreCase)) {
            return PolandSchemes.Nip;
        } else if (registration.Kind == InvoiceTaxRegistrationKind.Fiscal && id == InvoiceTaxRegistration.TaxScheme) {
            if (string.IsNullOrEmpty(country)) return null;
            EntityScheme? candidate = null;
            foreach (var item in EntityCatalog.Default.Schemes) {
                if (item.Kind != EntityKind.TaxId || !string.Equals(country, item.Country, StringComparison.OrdinalIgnoreCase)) continue;
                if (candidate != null) return null;
                candidate = item;
            }
            return candidate;
        }
        return EntityCatalog.Default.TryGetScheme(id, out var scheme) && scheme != null &&
            (scheme.Kind == EntityKind.TaxId || scheme.Kind == EntityKind.VatId) ? scheme : null;
    }

    private static EntityScheme? VatScheme(string? prefix) {
        if (prefix?.Length != 2) return null;
        string id = prefix.Equals("GB", StringComparison.OrdinalIgnoreCase) ? "GB.VAT" : "EU.VAT." + prefix;
        return EntityCatalog.Default.TryGetScheme(id, out var scheme) ? scheme : null;
    }

    internal static void CheckProvider(InvoicePayment payment, string path, InvoiceDiagnosticBuffer diagnostics) {
        if (payment.Account?.ProviderIdentifier is string provider && !FinancialSchemes.Bic.IsValid(provider))
            diagnostics.Add("INV-BIC", "The provider identifier is not a valid BIC. Check whether a local identifier is intended.",
                path + ".Account.ProviderIdentifier", InvoiceDiagnosticSeverity.Warning);
    }
}
