namespace OfficeAgent.Abstractions;

/// <summary>
/// Identifies a document managed by a configured provider connection.
/// </summary>
/// <remarks>
/// References contain stable provider identifiers, not credentials. <see cref="Version"/>
/// is provider-defined and is used for optimistic concurrency checks.
/// </remarks>
public sealed class DocumentReference
{
    /// <summary>Gets the provider type, for example <c>filesystem</c> or <c>sharepoint</c>.</summary>
    public string Provider { get; init; } = string.Empty;

    /// <summary>Gets the host-configured connection identifier.</summary>
    public string ConnectionId { get; init; } = string.Empty;

    /// <summary>Gets the provider-defined item identifier.</summary>
    public string ItemId { get; init; } = string.Empty;

    /// <summary>Gets the provider-defined version, ETag, or content hash.</summary>
    public string? Version { get; init; }

    /// <summary>Gets the display file name when known.</summary>
    public string? Name { get; init; }

    /// <summary>Gets the media type when known.</summary>
    public string? ContentType { get; init; }

    /// <summary>
    /// Gets a link that opens the document in a browser, such as a SharePoint or OneDrive item's
    /// web URL, when the provider has one. It carries no credential: opening it still needs the
    /// user's own access. <see langword="null"/> for providers without a web view.
    /// </summary>
    public string? WebUrl { get; init; }

    /// <summary>
    /// Creates a reference to a document inside a filesystem provider connection.
    /// </summary>
    public static DocumentReference ForFileSystem(string connectionId, string itemId, string? version = null) => new()
    {
        Provider = "filesystem",
        ConnectionId = connectionId,
        ItemId = itemId,
        Version = version
    };

    /// <summary>
    /// Creates a reference for an arbitrary provider type. Prefer
    /// <see cref="ForFileSystem(string, string, string?)"/> when you know the provider.
    /// </summary>
    public static DocumentReference For(string provider, string connectionId, string itemId, string? version = null) => new()
    {
        Provider = provider,
        ConnectionId = connectionId,
        ItemId = itemId,
        Version = version
    };
}

/// <summary>
/// Specifies how a provider saves transformed document content. Member order is part of
/// the contract - callers persisting these numerically depend on it - so the default is
/// set on <see cref="SaveDocumentOptions.Mode"/> rather than by making it the zero value.
/// </summary>
public enum SaveMode
{
    /// <summary>Create a non-destructive new version or sibling document.</summary>
    NewVersion,

    /// <summary>Create a separate document at the requested destination.</summary>
    NewDocument,

    /// <summary>
    /// Replace the source item after an optimistic concurrency check. This is the default:
    /// editing a document is expected to change that document, not leave the original
    /// untouched beside a copy the caller then has to find and reconcile.
    /// </summary>
    Replace
}

/// <summary>Provides provider-independent options for saving transformed content.</summary>
public sealed class SaveDocumentOptions
{
    /// <summary>
    /// Gets the save behavior. The default is <see cref="SaveMode.Replace"/>: the edit
    /// lands in the document it was aimed at, guarded by an optimistic version check.
    /// Choose <see cref="SaveMode.NewVersion"/> to keep the source and write a sibling.
    /// </summary>
    public SaveMode Mode { get; init; } = SaveMode.Replace;

    /// <summary>
    /// Gets the source version expected by the caller. When omitted, providers use the
    /// version carried by the source <see cref="DocumentReference"/>.
    /// </summary>
    public string? ExpectedVersion { get; init; }

    /// <summary>Gets an optional file name for a new version or document.</summary>
    public string? NewName { get; init; }

    /// <summary>
    /// Gets an optional provider-relative destination item id. Providers reject destinations
    /// outside their configured connection boundary.
    /// </summary>
    public string? DestinationItemId { get; init; }

    /// <summary>
    /// Gets the authenticated actor supplied by the host for the apply receipt. When
    /// omitted, <c>OfficeAgentClient</c> asks its registered audit actor provider.
    /// </summary>
    public AuditActor? Actor { get; init; }

    /// <summary>
    /// Gets the SHA-256 (lowercase hex) of the document bytes the caller previewed, from that
    /// preview's receipt. When set, the save is refused with <c>stale-snapshot</c> unless the
    /// document read for this save has exactly those bytes, so what is written is what was
    /// reviewed. The comparison and the save use the same read.
    /// </summary>
    public string? ExpectedInputSha256 { get; init; }
}
