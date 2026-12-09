using System.Net;
using System.Text;
using System.Text.Json;
using OfficeAgent.Core.DocumentProviders;
using OfficeAgent.SharePoint;

namespace OfficeAgent.Tests;

/// <summary>
/// On-Behalf-Of token-exchange tests over a fake Entra token endpoint: the provider
/// exchanges the captured user assertion for a Graph token, caches per user, surfaces
/// AADSTS errors, and refuses to run without an inbound user token.
/// </summary>
public class OnBehalfOfTokenTests
{
    [Fact]
    public async Task Exchanges_the_user_assertion_for_a_graph_token()
    {
        using var entra = new FakeEntra();
        string? userToken = "user-token-alice";
        var provider = new OnBehalfOfAccessTokenProvider(Options(), entra.Client, () => userToken);

        var graphToken = await provider.GetAccessTokenAsync();

        Assert.Equal("graph-for(user-token-alice)", graphToken);
        var exchange = Assert.Single(entra.Requests);
        Assert.Equal("urn:ietf:params:oauth:grant-type:jwt-bearer", exchange["grant_type"]);
        Assert.Equal("on_behalf_of", exchange["requested_token_use"]);
        Assert.Equal("user-token-alice", exchange["assertion"]);
        Assert.Equal("https://graph.microsoft.com/.default", exchange["scope"]);
    }

    [Fact]
    public async Task Caches_per_user_and_re_exchanges_for_a_different_user()
    {
        using var entra = new FakeEntra();
        string? userToken = "user-token-alice";
        var provider = new OnBehalfOfAccessTokenProvider(Options(), entra.Client, () => userToken);

        await provider.GetAccessTokenAsync();
        await provider.GetAccessTokenAsync();           // served from cache
        Assert.Single(entra.Requests);

        userToken = "user-token-bob";                   // different user → new exchange
        var bobToken = await provider.GetAccessTokenAsync();
        Assert.Equal("graph-for(user-token-bob)", bobToken);
        Assert.Equal(2, entra.Requests.Count);
    }

    [Fact]
    public async Task Fails_clearly_when_no_user_token_is_present()
    {
        using var entra = new FakeEntra();
        var provider = new OnBehalfOfAccessTokenProvider(Options(), entra.Client, () => null);

        var ex = await Assert.ThrowsAsync<DocumentProviderException>(() => provider.GetAccessTokenAsync());
        Assert.Equal(ProviderErrorCode.SignInRequired, ex.Code);
        Assert.Contains("On-Behalf-Of", ex.Message);
        Assert.Empty(entra.Requests);
    }

    [Fact]
    public async Task Token_failure_exposes_only_status_and_stable_error_code()
    {
        using var entra = new FakeEntra { FailWith = (HttpStatusCode.BadRequest, "invalid_grant", "AADSTS65001: The user has not consented.") };
        var provider = new OnBehalfOfAccessTokenProvider(Options(), entra.Client, () => "user-token-alice");

        var ex = await Assert.ThrowsAsync<DocumentProviderException>(() => provider.GetAccessTokenAsync());
        Assert.Equal(ProviderErrorCode.ConsentRequired, ex.Code);
        Assert.Contains("status 400", ex.Message);
        Assert.Contains("invalid_grant", ex.Message);
        Assert.DoesNotContain("AADSTS65001", ex.Message);
        Assert.DoesNotContain(Options().TenantId, ex.Message);
    }

    [Theory]
    [InlineData("interaction_required", "AADSTS50076: Due to a configuration change you must use multi-factor authentication.", "SignInRequired")]
    [InlineData("invalid_grant", "AADSTS500133: Assertion is not within its valid time range.", "SignInRequired")]
    [InlineData("consent_required", "AADSTS65001: The user or administrator has not consented.", "ConsentRequired")]
    [InlineData("invalid_grant", "AADSTS650052: The app needs access to a service your organization has not subscribed to.", "ConsentRequired")]
    public async Task A_failure_the_user_or_an_admin_fixes_gets_its_own_code(string error, string description, string expected)
    {
        using var entra = new FakeEntra { FailWith = (HttpStatusCode.BadRequest, error, description) };
        var provider = new OnBehalfOfAccessTokenProvider(Options(), entra.Client, () => "user-token-alice");

        var ex = await Assert.ThrowsAsync<DocumentProviderException>(() => provider.GetAccessTokenAsync());

        Assert.Equal(Enum.Parse<ProviderErrorCode>(expected), ex.Code);
    }

    [Fact]
    public async Task A_misconfigured_app_stays_a_host_error()
    {
        using var entra = new FakeEntra { FailWith = (HttpStatusCode.Unauthorized, "invalid_client", "AADSTS7000215: Invalid client secret provided.") };
        var provider = new OnBehalfOfAccessTokenProvider(Options(), entra.Client, () => "user-token-alice");

        var ex = await Assert.ThrowsAsync<InvalidOperationException>(() => provider.GetAccessTokenAsync());

        Assert.Contains("invalid_client", ex.Message);
    }

    [Fact]
    public void Ambient_user_context_flows_and_restores()
    {
        Assert.Null(GraphUserContext.CurrentUserAccessToken);
        using (GraphUserContext.Push("outer"))
        {
            Assert.Equal("outer", GraphUserContext.CurrentUserAccessToken);
            using (GraphUserContext.Push("inner"))
                Assert.Equal("inner", GraphUserContext.CurrentUserAccessToken);
            Assert.Equal("outer", GraphUserContext.CurrentUserAccessToken);
        }
        Assert.Null(GraphUserContext.CurrentUserAccessToken);
    }

    [Fact]
    public async Task Default_constructor_reads_the_ambient_context()
    {
        using var entra = new FakeEntra();
        var provider = new OnBehalfOfAccessTokenProvider(Options(), entra.Client);

        using (GraphUserContext.Push("user-token-carol"))
        {
            var token = await provider.GetAccessTokenAsync();
            Assert.Equal("graph-for(user-token-carol)", token);
        }
    }

    [Fact]
    public async Task A_client_assertion_replaces_the_secret_in_the_exchange()
    {
        using var entra = new FakeEntra();
        var options = Options();
        options.ClientSecret = string.Empty;
        options.ClientAssertionProvider = _ => Task.FromResult("managed-identity-jwt");
        var provider = new OnBehalfOfAccessTokenProvider(options, entra.Client, () => "user-token-alice");

        await provider.GetAccessTokenAsync();

        var exchange = Assert.Single(entra.Requests);
        Assert.Equal("urn:ietf:params:oauth:client-assertion-type:jwt-bearer", exchange["client_assertion_type"]);
        Assert.Equal("managed-identity-jwt", exchange["client_assertion"]);
        Assert.False(exchange.ContainsKey("client_secret"));
        Assert.Equal("user-token-alice", exchange["assertion"]);
    }

    [Fact]
    public async Task App_only_tokens_can_use_a_client_assertion_too()
    {
        using var entra = new FakeEntra();
        var provider = new AppOnlyAccessTokenProvider(new AppOnlyOptions
        {
            TenantId = "00000000-0000-0000-0000-000000000000",
            ClientId = "app-client-id",
            ClientAssertionProvider = _ => Task.FromResult("managed-identity-jwt"),
            Authority = "https://login.fake"
        }, entra.Client);

        await provider.GetAccessTokenAsync();

        var request = Assert.Single(entra.Requests);
        Assert.Equal("client_credentials", request["grant_type"]);
        Assert.Equal("managed-identity-jwt", request["client_assertion"]);
        Assert.False(request.ContainsKey("client_secret"));
    }

    [Fact]
    public void A_provider_needs_a_secret_or_an_assertion()
    {
        var options = Options();
        options.ClientSecret = string.Empty;

        var error = Assert.Throws<ArgumentException>(() => new OnBehalfOfAccessTokenProvider(options, new HttpClient(), () => "t"));
        Assert.Contains("ClientAssertionProvider", error.Message);
    }

    [Fact]
    public void A_connection_names_a_managed_identity_or_a_secret_but_not_both()
    {
        var connection = new OfficeAgent.Mcp.SharePointConnectionOptions { ConnectionId = "sharepoint", ClientSecret = "secret" };
        Assert.Null(OfficeAgent.Mcp.ManagedIdentityAssertion.For(connection));

        connection.ManagedIdentityClientId = "11111111-1111-1111-1111-111111111111";
        var both = Assert.Throws<InvalidOperationException>(() => OfficeAgent.Mcp.ManagedIdentityAssertion.For(connection));
        Assert.Contains("ManagedIdentityClientId", both.Message);

        connection.ClientSecret = string.Empty;
        Assert.NotNull(OfficeAgent.Mcp.ManagedIdentityAssertion.For(connection));
        connection.ManagedIdentityClientId = "system";
        Assert.NotNull(OfficeAgent.Mcp.ManagedIdentityAssertion.For(connection));
    }

    [Fact]
    public async Task The_managed_identity_is_asked_for_the_federation_audience()
    {
        var credential = new RecordingCredential();
        var assertion = new OfficeAgent.Mcp.ManagedIdentityAssertion(credential, "api://AzureADTokenExchange");

        Assert.Equal("mi-token", await assertion.GetAsync(CancellationToken.None));
        Assert.Equal(new[] { "api://AzureADTokenExchange/.default" }, credential.Scopes);
    }

    private sealed class RecordingCredential : Azure.Core.TokenCredential
    {
        public string[] Scopes { get; private set; } = Array.Empty<string>();

        public override Azure.Core.AccessToken GetToken(Azure.Core.TokenRequestContext requestContext, CancellationToken cancellationToken)
        {
            Scopes = requestContext.Scopes;
            return new Azure.Core.AccessToken("mi-token", DateTimeOffset.UtcNow.AddHours(1));
        }

        public override ValueTask<Azure.Core.AccessToken> GetTokenAsync(Azure.Core.TokenRequestContext requestContext, CancellationToken cancellationToken) =>
            new(GetToken(requestContext, cancellationToken));
    }

    private static OnBehalfOfOptions Options() => new()
    {
        TenantId = "00000000-0000-0000-0000-000000000000",
        ClientId = "api-client-id",
        ClientSecret = "api-secret",
        Authority = "https://login.fake"
    };

    private sealed class FakeEntra : IDisposable
    {
        public FakeEntra() => Client = new HttpClient(new Handler(this));

        public HttpClient Client { get; }
        public List<Dictionary<string, string>> Requests { get; } = new();
        public (HttpStatusCode Status, string Error, string Description)? FailWith { get; set; }

        public void Dispose() => Client.Dispose();

        private sealed class Handler : HttpMessageHandler
        {
            private readonly FakeEntra _entra;
            public Handler(FakeEntra entra) => _entra = entra;

            protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
            {
                var body = await request.Content!.ReadAsStringAsync().ConfigureAwait(false);
                var form = body.Split('&')
                    .Select(p => p.Split('='))
                    .ToDictionary(p => Uri.UnescapeDataString(p[0]), p => Uri.UnescapeDataString(p[1]));
                _entra.Requests.Add(form);

                if (_entra.FailWith is { } failure)
                    return Json(failure.Status, new { error = failure.Error, error_description = failure.Description });

                return Json(HttpStatusCode.OK, new
                {
                    access_token = $"graph-for({form.GetValueOrDefault("assertion") ?? "app"})",
                    expires_in = 3600
                });
            }

            private static HttpResponseMessage Json(HttpStatusCode status, object payload) => new(status)
            {
                Content = new StringContent(JsonSerializer.Serialize(payload), Encoding.UTF8, "application/json")
            };
        }
    }
}
