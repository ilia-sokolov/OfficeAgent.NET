namespace OfficeAgent.Bridge;

/// <summary>
/// Codes only the bridge produces; every other code is the engine's own. The library contract
/// (<c>docs/library-contract.json</c>) freezes these values the way the C# API baseline freezes
/// the public catalogues.
/// </summary>
internal static class BridgeErrorCodes
{
    public const string UnknownOperation = "unknown-operation";
    public const string UnknownHandle = "unknown-handle";
    public const string UnsupportedFile = "unsupported-file";
    public const string InvalidRequest = "invalid-request";
}
