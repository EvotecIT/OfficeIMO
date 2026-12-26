# OfficeIMO.GoogleWorkspace.Auth.GoogleApis

Optional adapters for applications that already use `Google.Apis.Auth`. The package keeps the shared OfficeIMO Google Workspace kernel free of Google SDK dependencies, supports `GoogleCredential`, `UserCredential` and any `ITokenAccess`, and provides an installed-application authorization entry point that always enables PKCE.

## Install

```sh
dotnet add package OfficeIMO.GoogleWorkspace.Auth.GoogleApis
```

Interactive authorization requires an application-provided `IGoogleWorkspaceTokenStore`. The convenience `GoogleInstalledApplicationAuthorization.AuthorizeAsync` method always requires a `GoogleWorkspaceCredentialBindingResolver`, because it returns a credential source that can participate in guarded sessions. The resolver must check the acquired token against provider-issued account and scope evidence; caller-entered labels do not qualify. Read-only applications that do not need verified mutation identity can call `AuthorizeCredentialAsync` and construct a resolver-free `GoogleApisCredentialSource` from the returned `UserCredential`. OfficeIMO intentionally provides no plaintext refresh-token store by default.

## Targets and dependencies

- OfficeIMO dependencies: `OfficeIMO.GoogleWorkspace`.
- External dependencies: `Google.Apis.Auth`.
- License: MIT.
