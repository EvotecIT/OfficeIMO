namespace OfficeIMO.AI.IntelligenceX;

/// <summary>Restricted SDK connection modes for document evidence.</summary>
public enum OfficeAIIntelligenceXTransport {
    /// <summary>IX's native ChatGPT transport using its configured local authentication store.</summary>
    ChatGpt,
    /// <summary>Explicit OpenAI-compatible HTTP endpoint, hosted or loopback-local.</summary>
    CompatibleHttp,
    /// <summary>Native Copilot HTTP requests through the shared IntelligenceX client.</summary>
    CopilotNative
}

/// <summary>Connection-only settings; document operations do not depend on these transport details.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeAIIntelligenceXOptions {
    /// <summary>Selected restricted transport.</summary>
    public OfficeAIIntelligenceXTransport Transport { get; set; } = OfficeAIIntelligenceXTransport.ChatGpt;
    /// <summary>Explicit API base URL for CompatibleHttp, including its version prefix when needed.</summary>
    public Uri? Endpoint { get; set; }
    /// <summary>Caller-supplied API credential; never included in results or diagnostics.</summary>
    public string? ApiKey { get; set; }
    /// <summary>Optional host-owned Copilot credential and connection settings. The SDK owns authentication and HTTP behavior.</summary>
    public global::IntelligenceX.Copilot.Native.CopilotNativeOptions? CopilotOptions { get; set; }
    /// <summary>Whether the compatible endpoint supports SSE. Non-streaming retains the same result contract.</summary>
    public bool Streaming { get; set; }
    /// <summary>Explicitly prefer the current local Codex login over IX's saved ChatGPT credential.</summary>
    public bool PreferCurrentCodexSession { get; set; }

    /// <summary>Host-owned authentication store. Use a distinct store for each application account boundary.</summary>
    public global::IntelligenceX.OpenAI.Auth.IAuthBundleStore? AuthStore { get; set; }

    /// <summary>Explicit ChatGPT account to select within the authentication store.</summary>
    public string? AccountId { get; set; }

    /// <summary>Allows importing the local Codex login. Hosts with isolated accounts should leave this disabled.</summary>
    public bool LoadCodexAuthJson { get; set; } = true;
}
