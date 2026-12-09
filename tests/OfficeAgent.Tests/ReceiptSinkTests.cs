using System.Text.Json;
using ModelContextProtocol.Protocol;
using OfficeAgent.Mcp;

namespace OfficeAgent.Tests;

/// <summary>
/// Committed receipts copied to a write-once Blob container, one blob each, with the tool and
/// connection and nothing a document holds.
/// </summary>
public sealed class ReceiptSinkTests
{
    private static readonly DateTimeOffset Now = new(2026, 12, 9, 10, 30, 0, TimeSpan.Zero);

    [Fact]
    public async Task A_committed_receipt_becomes_one_blob()
    {
        using var blobs = new FakeBlobService();
        var sink = new ReceiptSink(blobs.Client(), clock: () => Now);

        var written = await sink.WriteAsync("apply_plan", "contracts", Result(new
        {
            committed = true,
            outputName = "Confidential merger.docx",
            receipt = Receipt("Committed")
        }), CancellationToken.None);

        Assert.Equal(1, written);
        var (name, blob) = Assert.Single(blobs.Objects);
        Assert.StartsWith("receipts/2026/12/09/103000000-", name);
        Assert.Equal("application/json", blob.ContentType);
        using var record = JsonDocument.Parse(blob.Bytes);
        Assert.Equal("apply_plan", record.RootElement.GetProperty("tool").GetString());
        Assert.Equal("contracts", record.RootElement.GetProperty("connectionId").GetString());
        Assert.Equal("abc", record.RootElement.GetProperty("receipt").GetProperty("planSha256").GetString());
        Assert.DoesNotContain("Confidential merger", System.Text.Encoding.UTF8.GetString(blob.Bytes));
    }

    [Fact]
    public async Task Previews_and_rejections_are_not_copied()
    {
        using var blobs = new FakeBlobService();
        var sink = new ReceiptSink(blobs.Client(), clock: () => Now);

        Assert.Equal(0, await sink.WriteAsync("preview_plan", "c", Result(new { receipt = Receipt("Previewed") }), CancellationToken.None));
        Assert.Equal(0, await sink.WriteAsync("apply_plan", "c", Result(new { receipt = Receipt("Rejected") }), CancellationToken.None));
        Assert.Equal(0, await sink.WriteAsync("apply_plan", "c", Result(new { receipt = (object?)null }), CancellationToken.None));
        Assert.Equal(0, await sink.WriteAsync("inspect", "c",
            new CallToolResult { IsError = true, Content = [new TextContentBlock { Text = "boom" }] }, CancellationToken.None));
        Assert.Empty(blobs.Objects);
    }

    [Fact]
    public async Task Each_committed_item_of_a_batch_is_copied()
    {
        using var blobs = new FakeBlobService();
        var sink = new ReceiptSink(blobs.Client(), clock: () => Now);

        var written = await sink.WriteAsync("edit_documents", "c", Result(new
        {
            items = new object[]
            {
                new { status = "committed", receipt = Receipt("Committed") },
                new { status = "failed", receipt = Receipt("Rejected") },
                new { status = "committed", receipt = Receipt("Committed") }
            }
        }), CancellationToken.None);

        Assert.Equal(2, written);
        Assert.Equal(2, blobs.Objects.Count);
    }

    [Fact]
    public async Task A_store_failure_does_not_fail_the_call()
    {
        using var blobs = new FakeBlobService { WriteStatus = 403, WriteErrorCode = "AuthorizationPermissionMismatch" };
        var sink = new ReceiptSink(blobs.Client(), clock: () => Now);

        Assert.Equal(0, await sink.WriteAsync("apply_plan", "c", Result(new { receipt = Receipt("Committed") }), CancellationToken.None));
    }

    [Fact]
    public async Task Receipts_are_written_once_and_never_overwritten()
    {
        using var blobs = new FakeBlobService();
        var sink = new ReceiptSink(blobs.Client(), clock: () => Now);

        await sink.WriteAsync("apply_plan", "c", Result(new { receipt = Receipt("Committed") }), CancellationToken.None);

        var upload = Assert.Single(blobs.Requests, r => r.Method == "PUT");
        Assert.Equal("*", upload.Headers["If-None-Match"]);
    }

    /// <summary>What the MCP SDK sends for a tool that returns a string: a JSON string.</summary>
    private static CallToolResult Result(object payload) => new()
    {
        Content = [new TextContentBlock { Text = JsonSerializer.Serialize(JsonSerializer.Serialize(payload)) }]
    };

    private static object Receipt(string outcome) => new
    {
        receiptVersion = "1",
        planSha256 = "abc",
        inputSha256 = "def",
        outputSha256 = outcome == "Committed" ? "123" : null,
        outcome
    };
}
