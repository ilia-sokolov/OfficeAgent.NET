using System.Collections.Concurrent;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using OfficeAgent.Core.DocumentProviders;

namespace OfficeAgent.SharePoint;

/// <summary>
/// Supplies bearer tokens for Microsoft Graph calls. The provider asks for a token
/// per request; implementations own caching and refresh. Tokens never appear in
/// document references or tool results.
/// </summary>
public interface IAccessTokenProvider
{
    /// <summary>Returns a currently valid Graph access token.</summary>
    Task<string> GetAccessTokenAsync(CancellationToken cancellationToken = default);
}

/// <summary>Configures the app-only (OAuth2 client-credentials) flow against Microsoft Entra ID.</summary>
public sealed class AppOnlyOptions
{
    /// <summary>Gets or sets the Entra tenant id (GUID or domain).</summary>
    public string TenantId { get; set; } = string.Empty;

    /// <summary>Gets or sets the app registration's client id.</summary>
    public string ClientId { get; set; } = string.Empty;

    /// <summary>Gets or sets the app registration's client secret.</summary>
    public string ClientSecret { get; set; } = string.Empty;

    /// <summary>
    /// Gets or sets a source of client assertions (signed JWTs) to authenticate the app with
    /// instead of <see cref="ClientSecret"/>, such as a managed identity's token for a federated
    /// identity credential on the app registration. When set, no secret is sent or needed.
    /// </summary>
    public Func<CancellationToken, Task<string>>? ClientAssertionProvider { get; set; }

    /// <summary>Gets or sets the requested scope. The default is the Graph application scope.</summary>
    public string Scope { get; set; } = "https://graph.microsoft.com/.default";

    /// <summary>Gets or sets the token authority base URL.</summary>
    public string Authority { get; set; } = "https://login.microsoftonline.com";
}

/// <summary>
/// Acquires app-only Graph tokens via the OAuth2 client-credentials flow and caches
/// them until shortly before expiry. The service authenticates as itself (one shared
/// app identity, no user). Suitable for daemon-style hosts (the OfficeAgent MCP
/// server, background services) where no user is present.
/// </summary>
public sealed class AppOnlyAccessTokenProvider : IAccessTokenProvider
{
    private readonly AppOnlyOptions _options;
    private readonly HttpClient _http;
    private readonly SemaphoreSlim _gate = new(1, 1);
    private string? _token;
    private DateTimeOffset _expiresAt = DateTimeOffset.MinValue;

    /// <summary>Initializes the provider over an Entra app registration.</summary>
    public AppOnlyAccessTokenProvider(AppOnlyOptions options, HttpClient httpClient)
    {
        _options = options ?? throw new ArgumentNullException(nameof(options));
        _http = httpClient ?? throw new ArgumentNullException(nameof(httpClient));
        if (string.IsNullOrWhiteSpace(options.TenantId) ||
            string.IsNullOrWhiteSpace(options.ClientId) ||
            (string.IsNullOrWhiteSpace(options.ClientSecret) && options.ClientAssertionProvider is null))
            throw new ArgumentException("TenantId, ClientId, and ClientSecret or ClientAssertionProvider are required.", nameof(options));
    }

    /// <inheritdoc />
    public async Task<string> GetAccessTokenAsync(CancellationToken cancellationToken = default)
    {
        if (_token is not null && DateTimeOffset.UtcNow < _expiresAt)
            return _token;

        await _gate.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            if (_token is not null && DateTimeOffset.UtcNow < _expiresAt)
                return _token;

            var endpoint = $"{_options.Authority.TrimEnd('/')}/{_options.TenantId}/oauth2/v2.0/token";
            var form = new Dictionary<string, string>
            {
                ["grant_type"] = "client_credentials",
                ["client_id"] = _options.ClientId,
                ["scope"] = _options.Scope
            };
            await ClientCredential.AddAsync(form, _options.ClientSecret, _options.ClientAssertionProvider, cancellationToken).ConfigureAwait(false);
            using var request = new HttpRequestMessage(HttpMethod.Post, endpoint) { Content = new FormUrlEncodedContent(form) };

            using var response = await _http.SendAsync(request, cancellationToken).ConfigureAwait(false);
            var payload = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
                throw new InvalidOperationException(
                    $"Token acquisition failed with status {(int)response.StatusCode} for tenant '{_options.TenantId}'.");

            using var json = JsonDocument.Parse(payload);
            var token = json.RootElement.GetProperty("access_token").GetString()
                ?? throw new InvalidOperationException("The token response did not contain an access_token.");
            var expiresIn = json.RootElement.TryGetProperty("expires_in", out var e) ? e.GetInt32() : 300;

            _token = token;
            _expiresAt = DateTimeOffset.UtcNow.AddSeconds(Math.Max(60, expiresIn - 60));
            return token;
        }
        finally
        {
            _gate.Release();
        }
    }
}

/// <summary>Configures the OAuth2 On-Behalf-Of flow against Microsoft Entra ID.</summary>
public sealed class OnBehalfOfOptions
{
    /// <summary>Gets or sets the Entra tenant id (GUID or domain).</summary>
    public string TenantId { get; set; } = string.Empty;

    /// <summary>Gets or sets the middle-tier API's app registration client id.</summary>
    public string ClientId { get; set; } = string.Empty;

    /// <summary>Gets or sets the middle-tier API's client secret.</summary>
    public string ClientSecret { get; set; } = string.Empty;

    /// <summary>
    /// Gets or sets a source of client assertions (signed JWTs) to authenticate the app with
    /// instead of <see cref="ClientSecret"/>, such as a managed identity's token for a federated
    /// identity credential on the app registration. When set, no secret is sent or needed.
    /// </summary>
    public Func<CancellationToken, Task<string>>? ClientAssertionProvider { get; set; }

    /// <summary>Gets or sets the requested downstream scope. The default is the Graph application scope.</summary>
    public string Scope { get; set; } = "https://graph.microsoft.com/.default";

    /// <summary>Gets or sets the token authority base URL.</summary>
    public string Authority { get; set; } = "https://login.microsoftonline.com";
}

/// <summary>
/// Acquires Graph tokens with the OAuth2 On-Behalf-Of flow: it exchanges the end
/// user's access token (captured per request in <see cref="GraphUserContext"/>) for
/// a Graph token that carries the user's identity and delegated permissions, so the
/// SharePoint provider acts as the signed-in user rather than under a shared app
/// identity. Exchanged tokens are cached per user until shortly before expiry.
/// </summary>
/// <remarks>
/// This requires an inbound user token whose audience is the middle-tier API
/// (<see cref="OnBehalfOfOptions.ClientId"/>), the user's prior consent to that API,
/// and the API having the matching delegated Graph permission. It is therefore a
/// hosted-HTTP concern: a stdio host has no inbound user token, and a call with no
/// captured token fails with a clear error.
/// </remarks>
public sealed class OnBehalfOfAccessTokenProvider : IAccessTokenProvider
{
    private readonly OnBehalfOfOptions _options;
    private readonly HttpClient _http;
    private readonly Func<string?> _userTokenAccessor;
    private readonly ConcurrentDictionary<string, CachedToken> _cache = new(StringComparer.Ordinal);

    /// <summary>Initializes the provider over a middle-tier app registration.</summary>
    public OnBehalfOfAccessTokenProvider(OnBehalfOfOptions options, HttpClient httpClient)
        : this(options, httpClient, () => GraphUserContext.CurrentUserAccessToken)
    {
    }

    /// <summary>Initializes the provider with an explicit accessor for the inbound user token (testing/custom hosts).</summary>
    public OnBehalfOfAccessTokenProvider(OnBehalfOfOptions options, HttpClient httpClient, Func<string?> userTokenAccessor)
    {
        _options = options ?? throw new ArgumentNullException(nameof(options));
        _http = httpClient ?? throw new ArgumentNullException(nameof(httpClient));
        _userTokenAccessor = userTokenAccessor ?? throw new ArgumentNullException(nameof(userTokenAccessor));
        if (string.IsNullOrWhiteSpace(options.TenantId) ||
            string.IsNullOrWhiteSpace(options.ClientId) ||
            (string.IsNullOrWhiteSpace(options.ClientSecret) && options.ClientAssertionProvider is null))
            throw new ArgumentException("TenantId, ClientId, and ClientSecret or ClientAssertionProvider are required.", nameof(options));
    }

    /// <inheritdoc />
    public async Task<string> GetAccessTokenAsync(CancellationToken cancellationToken = default)
    {
        var userAssertion = _userTokenAccessor();
        if (string.IsNullOrWhiteSpace(userAssertion))
            throw new DocumentProviderException(
                ProviderErrorCode.SignInRequired,
                "The On-Behalf-Of flow requires the caller's access token, but none was captured for this request. " +
                "Host the MCP server over HTTP behind authentication so the inbound bearer token is available, or " +
                "configure client-credentials authentication for unattended scenarios.");

        var key = CacheKey(userAssertion!);
        if (_cache.TryGetValue(key, out var cached) && DateTimeOffset.UtcNow < cached.ExpiresAt)
        {
            // A cached result is an earlier exchange of this same assertion.
            GraphUserContext.MarkValidated(userAssertion!);
            return cached.Token;
        }

        var (token, expiresIn) = await ExchangeAsync(userAssertion!, cancellationToken).ConfigureAwait(false);
        var entry = new CachedToken(token, DateTimeOffset.UtcNow.AddSeconds(Math.Max(60, expiresIn - 60)));
        _cache[key] = entry;
        PruneExpired();
        GraphUserContext.MarkValidated(userAssertion!);
        return token;
    }

    private async Task<(string Token, int ExpiresIn)> ExchangeAsync(string userAssertion, CancellationToken cancellationToken)
    {
        var endpoint = $"{_options.Authority.TrimEnd('/')}/{_options.TenantId}/oauth2/v2.0/token";
        var form = new Dictionary<string, string>
        {
            ["grant_type"] = "urn:ietf:params:oauth:grant-type:jwt-bearer",
            ["client_id"] = _options.ClientId,
            ["assertion"] = userAssertion,
            ["scope"] = _options.Scope,
            ["requested_token_use"] = "on_behalf_of"
        };
        await ClientCredential.AddAsync(form, _options.ClientSecret, _options.ClientAssertionProvider, cancellationToken).ConfigureAwait(false);
        using var request = new HttpRequestMessage(HttpMethod.Post, endpoint) { Content = new FormUrlEncodedContent(form) };

        using var response = await _http.SendAsync(request, cancellationToken).ConfigureAwait(false);
        var payload = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
        if (!response.IsSuccessStatusCode)
        {
            var errorCode = ReadErrorCode(payload);
            var suffix = string.IsNullOrEmpty(errorCode) ? string.Empty : $", error '{errorCode}'";
            var message = $"On-Behalf-Of token exchange failed (status {(int)response.StatusCode}{suffix}).";
            throw ClassifyExchangeFailure(payload, errorCode) is { } code
                ? new DocumentProviderException(code, message)
                : new InvalidOperationException(message);
        }

        using var json = JsonDocument.Parse(payload);
        var token = json.RootElement.GetProperty("access_token").GetString()
            ?? throw new InvalidOperationException("The On-Behalf-Of token response did not contain an access_token.");
        var expiresIn = json.RootElement.TryGetProperty("expires_in", out var e) ? e.GetInt32() : 300;
        return (token, expiresIn);
    }

    // Entra ID error codes (AADSTS…) that mean the app lacks consent rather than the user a sign-in.
    private static readonly int[] ConsentErrorCodes = { 65001, 65004, 650052, 90094, 90095 };

    /// <summary>
    /// Which of the two user-fixable failures an unsuccessful exchange is, or null for anything
    /// else (a misconfigured app, an outage), which stays an internal error for the host.
    /// </summary>
    internal static ProviderErrorCode? ClassifyExchangeFailure(string payload, string errorCode)
    {
        var subError = string.Empty;
        var codes = new List<int>();
        try
        {
            using var json = JsonDocument.Parse(payload);
            if (json.RootElement.TryGetProperty("suberror", out var sub) && sub.ValueKind == JsonValueKind.String)
                subError = sub.GetString() ?? string.Empty;
            if (json.RootElement.TryGetProperty("error_codes", out var list) && list.ValueKind == JsonValueKind.Array)
                foreach (var item in list.EnumerateArray())
                    if (item.ValueKind == JsonValueKind.Number && item.TryGetInt32(out var value))
                        codes.Add(value);
            // Older endpoints send only the description, which starts with the AADSTS number.
            if (json.RootElement.TryGetProperty("error_description", out var description) &&
                description.ValueKind == JsonValueKind.String &&
                description.GetString() is { } text && text.StartsWith("AADSTS", StringComparison.Ordinal))
            {
                var digits = new string(text.Skip(6).TakeWhile(char.IsDigit).ToArray());
                if (int.TryParse(digits, System.Globalization.NumberStyles.None,
                        System.Globalization.CultureInfo.InvariantCulture, out var described))
                    codes.Add(described);
            }
        }
        catch (JsonException)
        {
        }

        if (errorCode == "consent_required" || subError == "consent_required" || codes.Any(ConsentErrorCodes.Contains))
            return ProviderErrorCode.ConsentRequired;
        if (errorCode is "interaction_required" or "invalid_grant" or "login_required")
            return ProviderErrorCode.SignInRequired;
        return null;
    }

    private static string ReadErrorCode(string payload)
    {
        if (string.IsNullOrWhiteSpace(payload)) return string.Empty;
        try
        {
            using var json = JsonDocument.Parse(payload);
            return json.RootElement.TryGetProperty("error", out var error)
                ? error.GetString() ?? string.Empty
                : string.Empty;
        }
        catch (JsonException)
        {
            return string.Empty;
        }
    }

    private void PruneExpired()
    {
        if (_cache.Count < 256) return;
        var now = DateTimeOffset.UtcNow;
        foreach (var pair in _cache)
            if (now >= pair.Value.ExpiresAt)
                _cache.TryRemove(pair.Key, out _);
    }

    private static string CacheKey(string userAssertion)
    {
        using var sha = SHA256.Create();
        var hash = sha.ComputeHash(Encoding.UTF8.GetBytes(userAssertion));
        return Convert.ToBase64String(hash);
    }

    private readonly struct CachedToken
    {
        public CachedToken(string token, DateTimeOffset expiresAt)
        {
            Token = token;
            ExpiresAt = expiresAt;
        }

        public string Token { get; }
        public DateTimeOffset ExpiresAt { get; }
    }
}

/// <summary>How the app proves its identity to the token endpoint: a client assertion when one is configured, else the secret.</summary>
internal static class ClientCredential
{
    internal const string AssertionType = "urn:ietf:params:oauth:client-assertion-type:jwt-bearer";

    internal static async Task AddAsync(
        IDictionary<string, string> form, string clientSecret, Func<CancellationToken, Task<string>>? assertionProvider, CancellationToken cancellationToken)
    {
        if (assertionProvider is null)
        {
            form["client_secret"] = clientSecret;
            return;
        }
        var assertion = await assertionProvider(cancellationToken).ConfigureAwait(false);
        if (string.IsNullOrWhiteSpace(assertion))
            throw new InvalidOperationException("The client assertion provider returned no assertion.");
        form["client_assertion_type"] = AssertionType;
        form["client_assertion"] = assertion;
    }
}
