using Azure;
using Azure.Storage.Blobs;
using Azure.Storage.Blobs.Models;
using OfficeAgent.AgentFramework;

namespace OfficeAgent.Mcp;

/// <summary>
/// Recent saves in Azure Blob Storage, one small blob per request key under
/// <c>recent-saves/</c>, so a retry that reaches another instance is still recognised. A blob
/// holds versions, hashes, the document's name, link and ids, and a change count, never content;
/// an expired one is deleted when it is next looked up, and a lifecycle rule removes the rest.
/// </summary>
internal sealed class BlobRecentSaveStore : IRecentSaveStore
{
    private const string Prefix = "recent-saves/";
    private readonly BlobContainerClient _container;

    internal BlobRecentSaveStore(BlobContainerClient container) =>
        _container = container ?? throw new ArgumentNullException(nameof(container));

    public async Task<RecentSave?> FindAsync(string key, CancellationToken cancellationToken = default)
    {
        if (!IsKey(key)) return null;
        try
        {
            var download = await Blob(key).DownloadContentAsync(cancellationToken).ConfigureAwait(false);
            var save = download.Value.Content.ToObjectFromJson<RecentSave>();
            if (save is not null && DateTimeOffset.UtcNow - save.SavedAt <= OfficeAgentTools.RecentSaveWindow) return save;
            await Blob(key).DeleteIfExistsAsync(cancellationToken: cancellationToken).ConfigureAwait(false);
            return null;
        }
        catch (RequestFailedException ex) when (ex.Status == 404)
        {
            return null;
        }
    }

    public async Task RememberAsync(string key, RecentSave save, CancellationToken cancellationToken = default)
    {
        if (!IsKey(key)) throw new ArgumentException("A recent-save key is a SHA-256 in lowercase hex.", nameof(key));
        await Blob(key).UploadAsync(BinaryData.FromObjectAsJson(save), new BlobUploadOptions
        {
            HttpHeaders = new BlobHttpHeaders { ContentType = "application/json" }
        }, cancellationToken).ConfigureAwait(false);
    }

    private BlobClient Blob(string key) => _container.GetBlobClient($"{Prefix}{key}.json");

    /// <summary>Only a key the tools compute names a blob, so a crafted key cannot reach another path.</summary>
    private static bool IsKey(string value) =>
        value is { Length: 64 } && value.All(c => c is >= '0' and <= '9' or >= 'a' and <= 'f');
}
