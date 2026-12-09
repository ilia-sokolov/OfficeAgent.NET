using OfficeAgent.Mcp;
using OfficeAgent.SharePoint;

namespace OfficeAgent.Tests;

/// <summary>
/// SharePoint registrations kept in Azure Blob Storage, so replicas share them: each store over
/// the same container resolves what another minted.
/// </summary>
public class BlobRegistrationStoreTests
{
    [Fact]
    public async Task A_registration_one_replica_makes_resolves_on_another()
    {
        using var blobs = new FakeBlobService();
        var first = new BlobRegistrationStore(blobs.Client(), "sharepoint");
        var second = new BlobRegistrationStore(blobs.Client(), "sharepoint");

        var id = await first.AddAsync(new SharePointItemRef("drive-1", "item-1"));

        Assert.Equal(new SharePointItemRef("drive-1", "item-1"), await second.ResolveAsync(id));
        Assert.True(await second.RemoveAsync(id));
        Assert.Null(await first.ResolveAsync(id));
        Assert.False(await first.RemoveAsync(id));
    }

    [Fact]
    public async Task Connections_do_not_see_each_other_s_registrations()
    {
        using var blobs = new FakeBlobService();
        var documents = new BlobRegistrationStore(blobs.Client(), "sharepoint");
        var templates = new BlobRegistrationStore(blobs.Client(), "templates");

        var id = await documents.AddAsync(new SharePointItemRef("drive-1", "item-1"));

        Assert.Null(await templates.ResolveAsync(id));
    }

    [Theory]
    [InlineData("../sharepoint/x")]
    [InlineData("not-an-id")]
    [InlineData("")]
    public async Task An_id_the_store_did_not_mint_resolves_to_nothing(string id)
    {
        using var blobs = new FakeBlobService();
        var store = new BlobRegistrationStore(blobs.Client(), "sharepoint");

        Assert.Null(await store.ResolveAsync(id));
        Assert.False(await store.RemoveAsync(id));
    }

    [Fact]
    public async Task An_item_without_ids_is_refused()
    {
        using var blobs = new FakeBlobService();
        var store = new BlobRegistrationStore(blobs.Client(), "sharepoint");

        await Assert.ThrowsAsync<ArgumentException>(() => store.AddAsync(new SharePointItemRef("", "item")));
    }
}
