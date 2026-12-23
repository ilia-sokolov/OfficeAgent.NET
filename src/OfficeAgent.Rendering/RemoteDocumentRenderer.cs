using System.Net;
using System.Net.Http.Headers;
using System.Text.Json;
using OfficeAgent.Abstractions;

namespace OfficeAgent.Rendering;

/// <summary>Where a <see cref="RemoteDocumentRenderer"/> sends documents, and its key.</summary>
public sealed class RemoteRendererOptions
{
    /// <summary>
    /// Gets the renderer service's base address, for example the internal address of the
    /// renderer container app. <c>/render</c> is appended. Must be https unless it is a loopback
    /// address.
    /// </summary>
    public Uri? Endpoint { get; init; }

    /// <summary>
    /// Gets the key the service expects as a bearer token: the value of its
    /// <c>OFFICEAGENT_RENDERER_KEY</c>.
    /// </summary>
    public string ApiKey { get; init; } = string.Empty;

    /// <summary>Allowance for the network round trip on top of the render timeout.</summary>
    public TimeSpan NetworkAllowance { get; init; } = TimeSpan.FromSeconds(20);
}

/// <summary>
/// Renders by sending the document to the renderer image running as a service
/// (<c>officeagent-render-worker --serve</c>), for hosts with no container engine of their own,
/// such as an Azure container app. The service renders each document in a fresh LibreOffice
/// profile, but its container lives across requests; for documents you do not trust from many
/// parties, <see cref="SandboxedDocumentRenderer"/> gives each render a fresh container.
/// </summary>
public sealed class RemoteDocumentRenderer : IDocumentRenderer
{
    private static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web);
    private static readonly HashSet<string> Extensions = new(StringComparer.OrdinalIgnoreCase) { ".docx", ".pptx", ".xlsx" };
    private readonly RemoteRendererOptions _options;
    private readonly HttpClient _http;

    /// <summary>Creates a renderer that sends documents to <see cref="RemoteRendererOptions.Endpoint"/>.</summary>
    /// <param name="options">The service address and key.</param>
    /// <param name="httpClient">The client to send with; <see langword="null"/> creates one.</param>
    public RemoteDocumentRenderer(RemoteRendererOptions options, HttpClient? httpClient = null)
    {
        _options = options ?? throw new ArgumentNullException(nameof(options));
        if (options.Endpoint is null || !options.Endpoint.IsAbsoluteUri)
            throw new ArgumentException("The renderer endpoint must be an absolute address.", nameof(options));
        if (options.Endpoint.Scheme != Uri.UriSchemeHttps && !options.Endpoint.IsLoopback)
            throw new ArgumentException("The renderer endpoint must use https: documents travel to it.", nameof(options));
        if (string.IsNullOrWhiteSpace(options.ApiKey))
            throw new ArgumentException("The renderer key is required.", nameof(options));
        _http = httpClient ?? new HttpClient { Timeout = Timeout.InfiniteTimeSpan };
    }

    /// <inheritdoc />
    public async Task<RenderResult> RenderAsync(Stream document, RenderOptions options, CancellationToken cancellationToken = default)
    {
        if (document is null) throw new ArgumentNullException(nameof(document));
        if (options is null) throw new ArgumentNullException(nameof(options));
        var fileName = Path.GetFileName(options.FileName);
        if (string.IsNullOrWhiteSpace(fileName) || !Extensions.Contains(Path.GetExtension(fileName)))
            return RenderResult.Failure(RenderFailureCodes.InvalidRenderOptions, "FileName must end in .docx, .pptx, or .xlsx.");

        using var buffer = new MemoryStream();
        var chunk = new byte[81920];
        int read;
        while ((read = await document.ReadAsync(chunk, cancellationToken).ConfigureAwait(false)) > 0)
        {
            buffer.Write(chunk, 0, read);
            if (buffer.Length > options.MaximumInputBytes)
                return RenderResult.Failure(RenderFailureCodes.InputLimitExceeded, "The document exceeded the configured input-size limit.");
        }

        var header = JsonSerializer.SerializeToUtf8Bytes(new
        {
            fileName,
            dpi = options.Dpi,
            timeoutMilliseconds = (int)Math.Min(int.MaxValue, options.Timeout.TotalMilliseconds),
            maximumInputBytes = options.MaximumInputBytes,
            maximumWorkingSetBytes = options.MaximumWorkingSetBytes,
            maximumPages = options.MaximumPages,
            maximumOutputBytes = options.MaximumOutputBytes,
            firstPage = options.FirstPage,
            lastPage = options.LastPage
        }, Json);
        var body = new byte[header.Length + 1 + buffer.Length];
        header.CopyTo(body, 0);
        body[header.Length] = (byte)'\n';
        buffer.GetBuffer().AsSpan(0, (int)buffer.Length).CopyTo(body.AsSpan(header.Length + 1));

        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        deadline.CancelAfter(options.Timeout + _options.NetworkAllowance);
        using var request = new HttpRequestMessage(HttpMethod.Post, new Uri(_options.Endpoint!, "render"))
        {
            Content = new ByteArrayContent(body)
        };
        request.Content.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", _options.ApiKey);
        try
        {
            using var response = await _http.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, deadline.Token).ConfigureAwait(false);
            if (response.StatusCode is HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden)
                return RenderResult.Failure(RenderFailureCodes.RendererUnavailable, "The renderer service refused the key.");
            if (response.StatusCode == HttpStatusCode.TooManyRequests)
                return RenderResult.Failure(RenderFailureCodes.RendererUnavailable, "The renderer service is busy; try again shortly.");
            if (!response.IsSuccessStatusCode)
                return RenderResult.Failure(RenderFailureCodes.RendererUnavailable, $"The renderer service answered {(int)response.StatusCode}.");

            var maximumResponse = options.MaximumOutputBytes * 4 / 3 + 1024 * 1024;
            using var stream = await response.Content.ReadAsStreamAsync(deadline.Token).ConfigureAwait(false);
            using var result = new MemoryStream();
            while ((read = await stream.ReadAsync(chunk, deadline.Token).ConfigureAwait(false)) > 0)
            {
                result.Write(chunk, 0, read);
                if (result.Length > maximumResponse)
                    return RenderResult.Failure(RenderFailureCodes.OutputLimitExceeded, "Rendering exceeded the configured output-size limit.");
            }
            return SandboxedDocumentRenderer.Map(result.ToArray(), options);
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            return RenderResult.Failure(RenderFailureCodes.RenderTimeout, "Rendering exceeded the configured time limit.");
        }
        catch (HttpRequestException)
        {
            return RenderResult.Failure(RenderFailureCodes.RendererUnavailable, "The renderer service could not be reached.");
        }
    }
}
