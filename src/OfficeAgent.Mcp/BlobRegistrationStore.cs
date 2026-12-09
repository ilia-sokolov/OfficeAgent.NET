using System.Text.Json;
using Azure;
using Azure.Storage.Blobs;
using Azure.Storage.Blobs.Models;
using OfficeAgent.SharePoint;

namespace OfficeAgent.Mcp;

/// <summary>
/// SharePoint registrations in Azure Blob Storage, one small blob per registration, so every
/// replica of the server resolves the same ids. A registration id is minted once and never
/// rewritten, so replicas need no lock. Blobs hold only drive and item ids.
/// </summary>
internal sealed class BlobRegistrationStore : ISharePointRegistrationStore
{
    private readonly BlobContainerClient _container;
    private readonly string _prefix;

    internal BlobRegistrationStore(BlobContainerClient container, string connectionId)
    {
        _container = container ?? throw new ArgumentNullException(nameof(container));
        _prefix = $"sharepoint/{Uri.EscapeDataString(connectionId)}/";
    }

    public async Task<string> AddAsync(SharePointItemRef item, CancellationToken cancellationToken = default)
    {
        if (string.IsNullOrWhiteSpace(item.DriveId) || string.IsNullOrWhiteSpace(item.ItemId))
            throw new ArgumentException("A drive id and a drive item id are required.", nameof(item));
        var id = Guid.NewGuid().ToString("N");
        var content = BinaryData.FromObjectAsJson(new Entry { DriveId = item.DriveId, ItemId = item.ItemId });
        // IfNoneMatch * refuses to overwrite: an id collision fails instead of moving a registration.
        await Blob(id).UploadAsync(content, new BlobUploadOptions
        {
            Conditions = new BlobRequestConditions { IfNoneMatch = ETag.All },
            HttpHeaders = new BlobHttpHeaders { ContentType = "application/json" }
        }, cancellationToken).ConfigureAwait(false);
        return id;
    }

    public async Task<SharePointItemRef?> ResolveAsync(string registrationId, CancellationToken cancellationToken = default)
    {
        if (!IsId(registrationId)) return null;
        try
        {
            var download = await Blob(registrationId).DownloadContentAsync(cancellationToken).ConfigureAwait(false);
            var entry = download.Value.Content.ToObjectFromJson<Entry>();
            return string.IsNullOrEmpty(entry?.DriveId) || string.IsNullOrEmpty(entry.ItemId)
                ? null
                : new SharePointItemRef(entry.DriveId, entry.ItemId);
        }
        catch (RequestFailedException ex) when (ex.Status == 404)
        {
            return null;
        }
    }

    public async Task<bool> RemoveAsync(string registrationId, CancellationToken cancellationToken = default)
    {
        if (!IsId(registrationId)) return false;
        var deleted = await Blob(registrationId).DeleteIfExistsAsync(cancellationToken: cancellationToken).ConfigureAwait(false);
        return deleted.Value;
    }

    private BlobClient Blob(string id) => _container.GetBlobClient($"{_prefix}{id}.json");

    /// <summary>Only ids this store minted name a blob, so a crafted id cannot reach another path.</summary>
    private static bool IsId(string value) =>
        value is { Length: 32 } && value.All(c => c is >= '0' and <= '9' or >= 'a' and <= 'f');

    private sealed class Entry
    {
        public string DriveId { get; set; } = string.Empty;
        public string ItemId { get; set; } = string.Empty;
    }
}
