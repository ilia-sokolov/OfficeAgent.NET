using System.Collections.Concurrent;
using System.Security.Cryptography;
using OfficeAgent.Abstractions;

namespace OfficeAgent.Core.DocumentProviders;

/// <summary>
/// Holds documents in the server's own memory for the life of the process, so an agent can
/// create and edit one without any storage being configured and without the bytes ever
/// travelling through the conversation.
/// </summary>
/// <remarks>
/// <para>
/// This is the answer to the one thing passing documents inline cannot do: chaining. An
/// agent that must hand the whole document back to make a second edit has to reproduce it
/// exactly, and a model reproducing several thousand characters of base64 gets a character
/// wrong often enough to matter - after which every later call fails on content that is no
/// longer a package. Here the agent passes a short opaque id instead, and the bytes stay on
/// this side of the conversation.
/// </para>
/// <para>
/// Nothing is persisted. The documents live as long as the provider instance does, which
/// for a stdio MCP server is the length of one session; when the process ends they are
/// gone. That is the intended lifetime, not a limitation to work around: a host that needs
/// the result keeps it by exporting the bytes or by configuring real storage.
/// </para>
/// <para>
/// Because the store is memory, its cap is a real one. <see cref="MemoryDocumentProviderOptions.MaximumTotalBytes"/>
/// bounds everything the connection holds at once, so a long session cannot grow until the
/// host runs out of memory.
/// </para>
/// <para>
/// One process can serve many callers, as an HTTP MCP server does. With
/// <see cref="MemoryDocumentProviderOptions.Partition"/> set, each document belongs to the
/// partition that added it, and a caller in another partition cannot list, open, save, remove
/// or even detect it by name.
/// </para>
/// </remarks>
public sealed class MemoryDocumentProvider : IDocumentProvider, IDocumentCreatingProvider, IDocumentListingProvider, IConnectionEditingDefaults, IConnectionGranularityDefaults, IConnectionCalculationDefaults
{
    /// <summary>The provider name reported on references and errors.</summary>
    public const string ProviderName = "memory";

    private readonly ConcurrentDictionary<string, Entry> _documents = new(StringComparer.Ordinal);
    private readonly MemoryDocumentProviderOptions _options;
    private readonly object _mutationGate = new();

    /// <summary>Initializes a provider for one connection.</summary>
    public MemoryDocumentProvider(string connectionId, MemoryDocumentProviderOptions? options = null)
    {
        if (string.IsNullOrWhiteSpace(connectionId))
            throw new ArgumentException("A connection id is required.", nameof(connectionId));

        ConnectionId = connectionId;
        _options = options ?? new MemoryDocumentProviderOptions();
    }

    /// <inheritdoc />
    public string Provider => ProviderName;

    /// <inheritdoc />
    public string ConnectionId { get; }

    /// <inheritdoc />
    public ChangeMode DefaultChangeMode => _options.DefaultChangeMode;

    /// <inheritdoc />
    public ChangeGranularity DefaultChangeGranularity => _options.DefaultChangeGranularity;

    /// <inheritdoc />
    public bool CalculateFormulas => _options.CalculateFormulas;

    /// <inheritdoc />
    public bool RejectFormulaErrors => _options.RejectFormulaErrors;

    /// <summary>Gets the number of documents currently held.</summary>
    public int Count => _documents.Count;

    /// <summary>Gets the total size of everything currently held, in bytes.</summary>
    public long TotalBytes
    {
        get
        {
            lock (_mutationGate)
                return TotalBytesUnsafe();
        }
    }

    /// <summary>
    /// Adds a document the caller already holds the bytes of, and returns its reference.
    /// This is how content enters an ephemeral connection - there is no external store to
    /// register a path against.
    /// </summary>
    public DocumentReference Add(string name, byte[] content)
    {
        if (content is null) throw new ArgumentNullException(nameof(content));

        var safeName = ValidateName(name);
        Require(content.LongLength <= _options.MaximumBytes, ProviderErrorCode.ContentTooLarge,
            $"Document exceeds the configured maximum of {_options.MaximumBytes} bytes.", itemId: null);
        var owned = content.ToArray();

        lock (_mutationGate)
            return AddUnsafe(safeName, owned);
    }

    /// <summary>Returns the bytes held under an item id.</summary>
    public byte[] Read(string itemId) => Locate(itemId).Bytes.ToArray();

    /// <summary>Returns the current reference for an item id, without reading its bytes.</summary>
    public DocumentReference Describe(string itemId) => Reference(itemId, Locate(itemId));

    /// <summary>Lists what the connection currently holds for the caller's partition, newest first is not implied.</summary>
    public IReadOnlyList<DocumentReference> List() =>
        Visible().Select(pair => Reference(pair.Key, pair.Value)).ToList();

    /// <inheritdoc />
    /// <remarks>
    /// An ephemeral connection has nothing to register <em>against</em>: there is no path
    /// or URL that names a document the host already has. Content arrives through
    /// <see cref="Add"/> or <see cref="CreateAsync"/> instead, and saying so plainly is
    /// better than accepting a source and inventing a meaning for it. The one source accepted
    /// is the id of a document the connection already holds, which is what <see cref="ListAsync"/>
    /// reports as its source: it returns that document's current reference and registers nothing
    /// new, so removing the result removes the document itself.
    /// </remarks>
    public Task<DocumentReference> RegisterAsync(string source, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var id = source?.Trim();
        if (!string.IsNullOrEmpty(id) && _documents.TryGetValue(id!, out var held) && IsVisible(held))
            return Task.FromResult(Reference(id!, held));

        throw Error(ProviderErrorCode.InvalidArgument,
            $"The '{ConnectionId}' connection keeps documents in memory and has no external source to register. " +
            "Create a document in it, or supply the content directly, instead of naming a path or URL.",
            itemId: null);
    }

    /// <inheritdoc />
    /// <remarks>
    /// Lists the documents the connection holds, in name order. Each entry's source is the
    /// document's id. The connection has no folders and no templates folder, so a query for
    /// templates returns an empty page and a folder other than the root is refused.
    /// </remarks>
    public Task<DocumentListPage> ListAsync(DocumentListQuery query, CancellationToken cancellationToken = default)
    {
        if (query is null) throw new ArgumentNullException(nameof(query));
        cancellationToken.ThrowIfCancellationRequested();
        if (query.Templates) return Task.FromResult(new DocumentListPage());
        if (!string.IsNullOrWhiteSpace(query.Folder) && query.Folder!.Trim() is not ("/" or "." or "\\"))
            throw Error(ProviderErrorCode.NotFound,
                $"The '{ConnectionId}' connection has no folders; list it without one.", itemId: null);

        var fingerprint = DocumentListingRules.Fingerprint(query, ProviderName);
        string? after = null;
        if (!string.IsNullOrWhiteSpace(query.ContinuationToken))
        {
            var parts = DocumentListingRules.DecodeToken(query.ContinuationToken!)?.Split(new[] { '\n' }, 3);
            if (parts is not { Length: 3 } || parts[0] != "m1" || parts[1] != fingerprint)
                throw Error(ProviderErrorCode.InvalidArgument,
                    "The continuation token does not belong to this listing. Start again without it.", itemId: null);
            after = parts[2];
        }

        var extensions = DocumentListingRules.Extensions(
            query, _options.AllowedExtensions.Count == 0 ? DefaultListedExtensions : _options.AllowedExtensions);
        var pageSize = DocumentListingRules.PageSize(query);
        // Ordered by name, then id, so the key a token carries is a total position: a document
        // added or removed between pages moves nothing it has not reached.
        var matches = Visible()
            .Where(pair => DocumentListingRules.Matches(pair.Value.Name, extensions, query))
            .Select(pair => (Key: pair.Value.Name.ToLowerInvariant() + "\n" + pair.Key, Id: pair.Key, Entry: pair.Value))
            .Where(item => after is null || string.CompareOrdinal(item.Key, after) > 0)
            .OrderBy(item => item.Key, StringComparer.Ordinal)
            .Take(pageSize + 1)
            .ToList();

        var page = matches.Take(pageSize).ToList();
        return Task.FromResult(new DocumentListPage
        {
            Items = page.Select(item => new DocumentListEntry
            {
                Source = item.Id,
                Name = item.Entry.Name,
                ContentType = OfficeContentTypes.ForName(item.Entry.Name),
                Length = item.Entry.Bytes.LongLength,
                LastModified = item.Entry.Modified,
                IsTemplate = DocumentListingRules.IsTemplateName(item.Entry.Name)
            }).ToList(),
            ContinuationToken = matches.Count > pageSize
                ? DocumentListingRules.EncodeToken($"m1\n{fingerprint}\n{page[page.Count - 1].Key}")
                : null
        });
    }

    /// <summary>What an empty allow-list (any extension) lists: the formats the engine edits.</summary>
    private static readonly string[] DefaultListedExtensions =
        { ".docx", ".pptx", ".xlsx", ".dotx", ".potx", ".xltx" };

    /// <inheritdoc />
    public Task<DocumentContent> OpenReadAsync(
        DocumentReference reference, CancellationToken cancellationToken = default)
    {
        if (reference is null) throw new ArgumentNullException(nameof(reference));
        cancellationToken.ThrowIfCancellationRequested();

        var entry = Locate(reference.ItemId);
        if (!string.IsNullOrEmpty(reference.Version) &&
            !string.Equals(reference.Version, entry.Version, StringComparison.Ordinal))
            throw new DocumentVersionConflictException(
                reference.Version!, entry.Version, ProviderName, ConnectionId, reference.ItemId);

        return Task.FromResult(new DocumentContent(
            Reference(reference.ItemId, entry),
            new MemoryStream(entry.Bytes, writable: false)));
    }

    /// <inheritdoc />
    public async Task<DocumentReference> SaveAsync(
        DocumentReference source,
        Stream content,
        SaveDocumentOptions options,
        CancellationToken cancellationToken = default)
    {
        if (source is null) throw new ArgumentNullException(nameof(source));
        if (content is null) throw new ArgumentNullException(nameof(content));
        if (options is null) throw new ArgumentNullException(nameof(options));

        Require(string.IsNullOrEmpty(options.DestinationItemId), ProviderErrorCode.InvalidArgument,
            "Item ids are opaque and provider-assigned; a destination id cannot be chosen by the caller.",
            source.ItemId);
        Require(options.Mode != SaveMode.Replace || string.IsNullOrWhiteSpace(options.NewName),
            ProviderErrorCode.InvalidArgument,
            "Replace mode overwrites the source in place and cannot rename.", source.ItemId);

        var existing = Locate(source.ItemId);

        var expectedVersion = options.ExpectedVersion ?? source.Version;
        if (!string.IsNullOrEmpty(expectedVersion) &&
            !string.Equals(expectedVersion, existing.Version, StringComparison.Ordinal))
            throw new DocumentVersionConflictException(
                expectedVersion!, existing.Version, ProviderName, ConnectionId, source.ItemId);

        var bytes = await ReadAllAsync(content, source.ItemId, cancellationToken).ConfigureAwait(false);
        Require(bytes.LongLength <= _options.MaximumBytes, ProviderErrorCode.ContentTooLarge,
            $"Document exceeds the configured maximum of {_options.MaximumBytes} bytes.", source.ItemId);

        lock (_mutationGate)
        {
            // The stream read above may take arbitrarily long. Re-read and re-check under
            // the same gate as the mutation so another successful writer cannot be lost.
            var current = Locate(source.ItemId);
            RequireExpectedVersion(expectedVersion, current, source.ItemId);

            if (options.Mode == SaveMode.Replace)
            {
                RequireRoomUnsafe(bytes.LongLength, replacing: current.Bytes.LongLength);
                var replaced = current with { Bytes = bytes, Version = Version(bytes), Modified = DateTimeOffset.UtcNow };
                _documents[source.ItemId] = replaced;
                return Reference(source.ItemId, replaced);
            }

            RequireRoomUnsafe(bytes.LongLength, replacing: 0);
            var name = string.IsNullOrWhiteSpace(options.NewName)
                ? NextVersionedNameUnsafe(current.Name)
                : ValidateName(options.NewName!);
            // A taken name is refused, as CreateAsync and every other provider refuse it, rather
            // than leaving two documents that share a name.
            Require(!NameTakenUnsafe(name),
                ProviderErrorCode.AlreadyExists,
                $"A document named '{name}' is already open in this connection.", itemId: source.ItemId);

            return AddUnsafe(name, bytes, roomAlreadyChecked: true);
        }
    }

    /// <summary>
    /// Removes every document held in one partition and returns how many bytes that freed.
    /// A host calls this when the caller that owned the partition is gone, so documents no one
    /// can reach any more stop counting toward <see cref="MemoryDocumentProviderOptions.MaximumTotalBytes"/>.
    /// Other partitions are untouched, and a partition that holds nothing frees nothing.
    /// </summary>
    /// <param name="partition">The partition name, as <see cref="MemoryDocumentProviderOptions.Partition"/> returns it.</param>
    public long RemovePartition(string partition)
    {
        if (partition is null) throw new ArgumentNullException(nameof(partition));
        long freed = 0;
        lock (_mutationGate)
        {
            foreach (var pair in _documents)
            {
                if (string.Equals(pair.Value.Partition, partition, StringComparison.Ordinal) &&
                    _documents.TryRemove(pair.Key, out var removed))
                    freed += removed.Bytes.LongLength;
            }
        }
        return freed;
    }

    /// <inheritdoc />
    /// <remarks>
    /// Unlike a provider over external storage, removing here really does discard the
    /// content: the store is the only copy. That is the point of an ephemeral connection,
    /// and it is what lets an agent clear a working document it is finished with. An unknown
    /// id fails with <see cref="ProviderErrorCode.NotFound"/>, as it does for every other
    /// provider: reporting success would tell an agent it removed something that was never there.
    /// </remarks>
    public Task RemoveAsync(DocumentReference reference, CancellationToken cancellationToken = default)
    {
        if (reference is null) throw new ArgumentNullException(nameof(reference));
        lock (_mutationGate)
        {
            if (!_documents.TryGetValue(reference.ItemId, out var held) || !IsVisible(held) ||
                !_documents.TryRemove(reference.ItemId, out _))
                throw Error(ProviderErrorCode.NotFound,
                    $"No document with id '{reference.ItemId}' is open in this connection.",
                    reference.ItemId);
        }
        return Task.CompletedTask;
    }

    /// <inheritdoc />
    public async Task<DocumentReference> CreateAsync(
        string name, Stream content, CancellationToken cancellationToken = default)
    {
        if (content is null) throw new ArgumentNullException(nameof(content));

        var safeName = ValidateName(name);
        var bytes = await ReadAllAsync(content, itemId: null, cancellationToken).ConfigureAwait(false);

        lock (_mutationGate)
        {
            Require(!NameTakenUnsafe(safeName),
                ProviderErrorCode.AlreadyExists,
                $"A document named '{safeName}' is already open in this connection.", itemId: null);
            return AddUnsafe(safeName, bytes);
        }
    }

    // ── Internals ────────────────────────────────────────────────────────

    private sealed record Entry(string Name, byte[] Bytes, string Version, DateTimeOffset Modified, string Partition);

    /// <summary>The caller's partition, or the shared one when the host sets none.</summary>
    private string CurrentPartition => _options.Partition?.Invoke() ?? string.Empty;

    private bool IsVisible(Entry entry) => string.Equals(entry.Partition, CurrentPartition, StringComparison.Ordinal);

    private IEnumerable<KeyValuePair<string, Entry>> Visible()
    {
        var partition = CurrentPartition;
        return _documents.Where(pair => string.Equals(pair.Value.Partition, partition, StringComparison.Ordinal));
    }

    /// <summary>Whether the caller's partition already holds a document by this name.</summary>
    private bool NameTakenUnsafe(string name) =>
        Visible().Any(pair => string.Equals(pair.Value.Name, name, StringComparison.OrdinalIgnoreCase));

    private Entry Locate(string itemId) =>
        _documents.TryGetValue(itemId, out var entry) && IsVisible(entry)
            ? entry
            : throw Error(ProviderErrorCode.NotFound,
                $"No document with id '{itemId}' is open in this connection. " +
                "Documents here live only for the session, so an id from an earlier run no longer resolves.",
                itemId);

    private DocumentReference Reference(string itemId, Entry entry) => new()
    {
        Provider = ProviderName,
        ConnectionId = ConnectionId,
        ItemId = itemId,
        Name = entry.Name,
        ContentType = OfficeContentTypes.ForName(entry.Name),
        Version = entry.Version
    };

    private string ValidateName(string name)
    {
        Require(!string.IsNullOrWhiteSpace(name), ProviderErrorCode.InvalidArgument,
            "A document name is required, including its extension (for example 'report.docx').", itemId: null);

        var trimmed = name.Trim();
        Require(
            trimmed.IndexOfAny(InvalidNameChars) < 0 && !trimmed.Any(char.IsControl),
            ProviderErrorCode.InvalidArgument,
            "A document name must be a bare file name without path separators or control characters.",
            itemId: null);

        var extension = Path.GetExtension(trimmed);
        Require(
            _options.AllowedExtensions.Count == 0 ||
            _options.AllowedExtensions.Any(allowed => string.Equals(allowed, extension, StringComparison.OrdinalIgnoreCase)),
            ProviderErrorCode.InvalidArgument,
            $"'{extension}' is not an allowed extension for this connection. Allowed: {string.Join(", ", _options.AllowedExtensions)}.",
            itemId: null);

        return trimmed;
    }

    /// <summary>
    /// Keeps the connection inside its total budget. The store is memory, so an
    /// unbounded one is a leak with a friendly name.
    /// </summary>
    private void RequireRoomUnsafe(long incoming, long replacing)
    {
        var projected = TotalBytesUnsafe() - replacing + incoming;
        Require(projected <= _options.MaximumTotalBytes, ProviderErrorCode.ContentTooLarge,
            $"The '{ConnectionId}' connection holds documents in memory and is limited to " +
            $"{_options.MaximumTotalBytes} bytes in total; this would take it to {projected}. " +
            "Remove a document you have finished with, or configure a larger limit.",
            itemId: null);
    }

    /// <summary>A sibling name for a NewVersion save, matching the filesystem provider's shape.</summary>
    private string NextVersionedNameUnsafe(string name)
    {
        var stem = Path.GetFileNameWithoutExtension(name);
        var extension = Path.GetExtension(name);

        for (var version = 2; ; version++)
        {
            var candidate = $"{stem}.v{version}{extension}";
            if (!NameTakenUnsafe(candidate))
                return candidate;
        }
    }

    private async Task<byte[]> ReadAllAsync(
        Stream content,
        string? itemId,
        CancellationToken cancellationToken)
    {
        if (content.CanSeek && content.Length - content.Position > _options.MaximumBytes)
            throw Error(
                ProviderErrorCode.ContentTooLarge,
                $"Document exceeds the configured maximum of {_options.MaximumBytes} bytes.",
                itemId);

        using var buffer = new MemoryStream();
        var chunk = new byte[81920];
        while (true)
        {
            var read = await content.ReadAsync(chunk, 0, chunk.Length, cancellationToken).ConfigureAwait(false);
            if (read == 0) break;
            if (buffer.Length + read > _options.MaximumBytes)
                throw Error(
                    ProviderErrorCode.ContentTooLarge,
                    $"Document exceeds the configured maximum of {_options.MaximumBytes} bytes.",
                    itemId);
            await buffer.WriteAsync(chunk, 0, read, cancellationToken).ConfigureAwait(false);
        }
        return buffer.ToArray();
    }

    private DocumentReference AddUnsafe(string name, byte[] ownedContent, bool roomAlreadyChecked = false)
    {
        if (!roomAlreadyChecked) RequireRoomUnsafe(ownedContent.LongLength, replacing: 0);

        var itemId = Guid.NewGuid().ToString("N");
        var entry = new Entry(name, ownedContent, Version(ownedContent), DateTimeOffset.UtcNow, CurrentPartition);
        _documents[itemId] = entry;
        return Reference(itemId, entry);
    }

    private long TotalBytesUnsafe() => _documents.Values.Sum(entry => (long)entry.Bytes.Length);

    private void RequireExpectedVersion(string? expectedVersion, Entry current, string itemId)
    {
        if (!string.IsNullOrEmpty(expectedVersion) &&
            !string.Equals(expectedVersion, current.Version, StringComparison.Ordinal))
            throw new DocumentVersionConflictException(
                expectedVersion!, current.Version, ProviderName, ConnectionId, itemId);
    }

    private static string Version(byte[] bytes)
    {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", string.Empty);
    }

    private void Require(bool condition, ProviderErrorCode code, string message, string? itemId)
    {
        if (!condition) throw Error(code, message, itemId);
    }

    private DocumentProviderException Error(ProviderErrorCode code, string message, string? itemId) =>
        new(code, message, ProviderName, ConnectionId, itemId);

    private static readonly char[] InvalidNameChars =
        { '<', '>', ':', '"', '|', '?', '*', '/', '\\', '\0' };
}

/// <summary>Options for a <see cref="MemoryDocumentProvider"/> connection.</summary>
public sealed class MemoryDocumentProviderOptions
{
    /// <summary>Gets or sets the largest single document the connection accepts. Defaults to 25 MB.</summary>
    public long MaximumBytes { get; set; } = 25L * 1024 * 1024;

    /// <summary>
    /// Gets or sets the total the connection may hold at once. Defaults to 100 MB - the
    /// store is process memory, so this bound is what keeps a long session from growing
    /// without limit.
    /// </summary>
    public long MaximumTotalBytes { get; set; } = 100L * 1024 * 1024;

    /// <summary>Gets or sets the extensions the connection accepts. Empty means any.</summary>
    public IList<string> AllowedExtensions { get; set; } = new List<string> { ".docx", ".pptx", ".xlsx" };

    /// <summary>
    /// Gets or sets the change mode for an operation that does not state one. Defaults to
    /// <see cref="ChangeMode.Tracked"/>, as every other connection does.
    /// </summary>
    public ChangeMode DefaultChangeMode { get; set; } = ChangeMode.Tracked;

    /// <summary>
    /// Gets or sets the granularity for a <c>changeText</c> that does not state one. Defaults
    /// to <see cref="ChangeGranularity.Span"/>, as every other connection does.
    /// </summary>
    public ChangeGranularity DefaultChangeGranularity { get; set; } = ChangeGranularity.Span;

    /// <summary>
    /// Gets or sets whether a workbook previewed or committed through this connection has its
    /// formulas calculated, so the saved file carries current values instead of none or stale
    /// ones. Takes effect only when a formula evaluator is registered
    /// (<c>AddExcelFormulaCalculation</c>); without one, nothing is calculated. Defaults to
    /// <see langword="false"/>.
    /// </summary>
    public bool CalculateFormulas { get; set; }

    /// <summary>
    /// Gets or sets whether a plan whose calculation produces a new formula error (such as
    /// <c>#DIV/0!</c> or <c>#REF!</c>) or a circular reference is refused with
    /// <c>formula-error</c> instead of committed with the errors reported. Applies only with
    /// <see cref="CalculateFormulas"/>. Defaults to <see langword="false"/>.
    /// </summary>
    public bool RejectFormulaErrors { get; set; }

    /// <summary>
    /// Gets or sets a function that names the current caller's partition. Each document belongs
    /// to the partition that added it and is invisible to every other one, so callers sharing one
    /// process cannot see each other's documents. <see langword="null"/>, the default, or a
    /// function returning <see langword="null"/>, puts every document in one shared partition,
    /// which suits a single-user host such as a stdio server. The total size cap applies to all
    /// partitions together.
    /// </summary>
    public Func<string?>? Partition { get; set; }
}
