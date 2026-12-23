using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.Logging;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using OfficeAgent.Abstractions;

/// <summary>
/// The worker as a service: POST /render with the stdin protocol as the body, GET /healthz for
/// probes. One render at a time per replica by default; a caller over the limit gets 429.
/// </summary>
internal static class Service
{
    public static async Task<int> RunAsync(string[] args)
    {
        var key = Environment.GetEnvironmentVariable("OFFICEAGENT_RENDERER_KEY") ?? "";
        if (key.Length < 32)
        {
            Console.Error.WriteLine("officeagent-render-worker: set OFFICEAGENT_RENDERER_KEY to a key of at least 32 characters.");
            return 2;
        }
        var expected = SHA256.HashData(Encoding.UTF8.GetBytes(key));
        var concurrency = int.TryParse(Environment.GetEnvironmentVariable("OFFICEAGENT_RENDERER_CONCURRENCY"), out var value) && value > 0 ? value : 1;
        var slots = new SemaphoreSlim(concurrency, concurrency);
        var defaults = new RenderOptions();

        var builder = WebApplication.CreateSlimBuilder(args);
        builder.Logging.ClearProviders();
        builder.WebHost.ConfigureKestrel(kestrel => kestrel.Limits.MaxRequestBodySize = defaults.MaximumInputBytes + 64 * 1024);
        var app = builder.Build();

        app.MapGet("/healthz", () => Results.Text("ok"));
        app.MapPost("/render", async (HttpContext context) =>
        {
            var presented = context.Request.Headers.Authorization.ToString();
            var token = presented.StartsWith("Bearer ", StringComparison.Ordinal) ? presented[7..] : "";
            if (!CryptographicOperations.FixedTimeEquals(SHA256.HashData(Encoding.UTF8.GetBytes(token)), expected))
                return Results.StatusCode(StatusCodes.Status401Unauthorized);
            if (!await slots.WaitAsync(TimeSpan.Zero))
                return Results.StatusCode(StatusCodes.Status429TooManyRequests);
            try
            {
                (RenderRequest Header, byte[]? Document) request;
                try
                {
                    request = await Worker.ReadRequestAsync(context.Request.Body);
                }
                catch (Exception ex) when (ex is JsonException or InvalidDataException)
                {
                    return Results.StatusCode(StatusCodes.Status400BadRequest);
                }
                // The caller holds the key, but the service still keeps to its own ceilings.
                var header = request.Header with
                {
                    TimeoutMilliseconds = Math.Min(request.Header.TimeoutMilliseconds, (int)defaults.Timeout.TotalMilliseconds),
                    MaximumInputBytes = Math.Min(request.Header.MaximumInputBytes, defaults.MaximumInputBytes),
                    MaximumWorkingSetBytes = Math.Min(request.Header.MaximumWorkingSetBytes, defaults.MaximumWorkingSetBytes),
                    MaximumPages = Math.Min(request.Header.MaximumPages, defaults.MaximumPages),
                    MaximumOutputBytes = Math.Min(request.Header.MaximumOutputBytes, defaults.MaximumOutputBytes),
                    Dpi = Math.Clamp(request.Header.Dpi, 36, 300)
                };
                var response = await Worker.RenderAsync((header, request.Document));
                return Results.Json(response with { Audit = null }, Protocol.Json);
            }
            finally
            {
                slots.Release();
            }
        });

        await app.RunAsync();
        return 0;
    }
}
