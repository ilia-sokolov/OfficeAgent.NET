using System.Collections.Concurrent;

namespace OfficeAgent.AgentFramework;

/// <summary>
/// Where the Copilot profile's <c>revise_document</c> and <c>update_workbook</c> remember their
/// recent saves, so a retried call is answered with the first result instead of being applied
/// again. Keys are opaque SHA-256 hex strings; a record holds versions, hashes, the document's
/// name, link and ids, and a change count, never document content.
/// </summary>
/// <remarks>
/// The default keeps records in the process. A host running several instances behind a load
/// balancer gives every instance the same shared store, since a retry may reach another
/// instance. A store that fails is not fatal: a lookup that throws is treated as no record, and
/// a save that cannot be remembered is still reported as saved.
/// </remarks>
public interface IRecentSaveStore
{
    /// <summary>Returns the record saved under <paramref name="key"/>, or <see langword="null"/>.</summary>
    Task<RecentSave?> FindAsync(string key, CancellationToken cancellationToken = default);

    /// <summary>Saves <paramref name="save"/> under <paramref name="key"/>, replacing any earlier record.</summary>
    Task RememberAsync(string key, RecentSave save, CancellationToken cancellationToken = default);
}

/// <summary>
/// One remembered save. A later identical request is a retry when the document still has
/// <see cref="Version"/> or, failing that, exactly the bytes <see cref="Sha256"/> names: for a
/// save in place, those of the saved document; for a save as a copy, those of the unchanged
/// source.
/// </summary>
public sealed record RecentSave
{
    /// <summary>Gets the storage version the document had after the save, or the source's for a copy.</summary>
    public string? Version { get; init; }

    /// <summary>Gets the SHA-256 of the same bytes, as the receipt records it.</summary>
    public string? Sha256 { get; init; }

    /// <summary>Gets when the save was made.</summary>
    public DateTimeOffset SavedAt { get; init; }

    /// <summary>Gets the saved document's name.</summary>
    public string Name { get; init; } = string.Empty;

    /// <summary>Gets the saved document's browser link, where storage has one.</summary>
    public string? Link { get; init; }

    /// <summary>Gets the saved document's connection.</summary>
    public string? ConnectionId { get; init; }

    /// <summary>Gets the saved document's id.</summary>
    public string? DocumentId { get; init; }

    /// <summary>Gets how many changes the save made.</summary>
    public int Changes { get; init; }
}

/// <summary>Recent saves in process memory, bounded in number and dropped once expired.</summary>
internal sealed class InMemoryRecentSaveStore : IRecentSaveStore
{
    /// <summary>The most records kept; past it, expired and then the oldest records are dropped.</summary>
    internal const int MaximumRecords = 10_000;

    private readonly ConcurrentDictionary<string, RecentSave> _saves = new(StringComparer.Ordinal);

    public Task<RecentSave?> FindAsync(string key, CancellationToken cancellationToken = default) =>
        Task.FromResult(_saves.TryGetValue(key, out var save) ? save : null);

    public Task RememberAsync(string key, RecentSave save, CancellationToken cancellationToken = default)
    {
        _saves[key] = save;
        if (_saves.Count > MaximumRecords)
        {
            var cutoff = DateTimeOffset.UtcNow - OfficeAgentTools.RecentSaveWindow;
            foreach (var expired in _saves.Where(entry => entry.Value.SavedAt < cutoff).ToList())
                _saves.TryRemove(expired.Key, out _);
            foreach (var oldest in _saves.OrderBy(entry => entry.Value.SavedAt).Take(_saves.Count - MaximumRecords).ToList())
                _saves.TryRemove(oldest.Key, out _);
        }
        return Task.CompletedTask;
    }
}
