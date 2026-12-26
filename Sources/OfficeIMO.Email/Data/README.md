# OfficeIMO.Email.Data

`OfficeIMO.Email.Data` is the small convenience API included in `OfficeIMO.Email` for applications that receive mixed
persisted email and Outlook data. `EmailDataArtifact.Open` detects the source and returns the existing email, Store,
or AddressBook public type.

```csharp
using OfficeIMO.Email.Data;

using EmailDataArtifact result = EmailDataArtifact.Open("unknown-file");

switch (result.Kind) {
    case EmailDataArtifactKind.EmailDocument:
        Console.WriteLine(result.Email!.Subject);
        break;
    case EmailDataArtifactKind.Store:
        Console.WriteLine(result.Store!.Folders.Count);
        break;
    case EmailDataArtifactKind.OfflineAddressBook:
        Console.WriteLine(result.AddressBook!.DeclaredEntryCount);
        break;
}
```

The facade does not copy parsers, property models, store queries, or mutation logic. Advanced callers can use the
owning API directly. For ambiguous paths, set `EmailDataOpenOptions.ExpectedKind`. Email files are read in
full, so protected artifacts can be passed through unchanged.

Profile discovery, account settings, synchronization state, search indexes, `.nk2`, and modern Outlook autocomplete
caches are intentionally outside this API. They need a real consumer and format-specific safety contract before a
separate Profile owner is justified.
