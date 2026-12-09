using System.Security.Claims;
using System.Text;
using System.Text.Json;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.Configuration;
using OfficeAgent.AgentFramework;
using OfficeAgent.Mcp;

namespace OfficeAgent.Tests;

/// <summary>
/// Connection access from Entra groups and app roles: readers read, writers also write, and a
/// connection with no rule is closed once any rule exists.
/// </summary>
public sealed class GroupAccessPolicyTests
{
    private static readonly GroupAccessPolicy Policy = new(new[]
    {
        new ConnectionAccessRuleOptions { ConnectionId = "contracts", ReadGroups = { "legal-readers" }, WriteGroups = { "legal-editors" } },
        new ConnectionAccessRuleOptions { ConnectionId = "templates", ReadGroups = { "Template.Read" } }
    });

    [Theory]
    [InlineData("legal-readers", ConnectionCapability.Read, true)]
    [InlineData("legal-readers", ConnectionCapability.Register, true)]
    [InlineData("legal-readers", ConnectionCapability.Edit, false)]
    [InlineData("legal-readers", ConnectionCapability.Create, false)]
    [InlineData("legal-readers", ConnectionCapability.Delete, false)]
    [InlineData("legal-editors", ConnectionCapability.Read, true)]
    [InlineData("legal-editors", ConnectionCapability.Edit, true)]
    [InlineData("legal-editors", ConnectionCapability.Create, true)]
    [InlineData("marketing", ConnectionCapability.Read, false)]
    public async Task Readers_read_and_writers_also_write(string group, ConnectionCapability capability, bool allowed)
    {
        Assert.Equal(allowed, await Policy.IsAllowedAsync(User(("groups", group)), "contracts", capability));
    }

    [Fact]
    public async Task An_app_role_counts_like_a_group()
    {
        Assert.True(await Policy.IsAllowedAsync(User(("roles", "Template.Read")), "templates", ConnectionCapability.Read));
        Assert.False(await Policy.IsAllowedAsync(User(("roles", "Template.Read")), "templates", ConnectionCapability.Create));
    }

    [Fact]
    public async Task A_connection_without_a_rule_is_closed_unless_a_star_rule_covers_it()
    {
        Assert.False(await Policy.IsAllowedAsync(User(("groups", "legal-editors")), "session", ConnectionCapability.Read));

        var withDefault = new GroupAccessPolicy(new[]
        {
            new ConnectionAccessRuleOptions { ConnectionId = "contracts", WriteGroups = { "legal-editors" } },
            new ConnectionAccessRuleOptions { ConnectionId = "*", WriteGroups = { "everyone" } }
        });
        Assert.True(await withDefault.IsAllowedAsync(User(("groups", "everyone")), "session", ConnectionCapability.Create));
        // A connection's own rule replaces the default rather than adding to it.
        Assert.False(await withDefault.IsAllowedAsync(User(("groups", "everyone")), "contracts", ConnectionCapability.Read));
    }

    [Fact]
    public async Task An_anonymous_caller_is_refused()
    {
        Assert.False(await Policy.IsAllowedAsync(new ClaimsPrincipal(new ClaimsIdentity()), "contracts", ConnectionCapability.Read));
    }

    [Fact]
    public void The_easy_auth_header_becomes_the_caller()
    {
        var principal = EasyAuthPrincipalAccessor.Parse(Header(("oid", "user-1"), ("groups", "g1"), ("groups", "g2"), ("roles", "Editor")));

        Assert.True(principal.Identity!.IsAuthenticated);
        Assert.Equal(new[] { "g1", "g2" }, principal.FindAll("groups").Select(c => c.Value));
        Assert.True(principal.IsInRole("Editor"));
    }

    [Theory]
    [InlineData("not base64!")]
    [InlineData("bm90IGpzb24=")]
    [InlineData("e30=")]
    [InlineData("eyJjbGFpbXMiOltdfQ==")]
    public void A_malformed_header_is_an_anonymous_caller(string header)
    {
        Assert.False(EasyAuthPrincipalAccessor.Parse(header).Identity!.IsAuthenticated);
    }

    [Fact]
    public void The_accessor_reads_the_current_request()
    {
        var context = new DefaultHttpContext();
        context.Request.Headers[EasyAuthPrincipalAccessor.HeaderName] = Header(("groups", "g1"));
        var http = new HttpContextAccessor { HttpContext = context };
        var accessor = new EasyAuthPrincipalAccessor(http);

        Assert.Equal("g1", accessor.Principal.FindFirst("groups")!.Value);

        context.Request.Headers.Remove(EasyAuthPrincipalAccessor.HeaderName);
        Assert.False(accessor.Principal.Identity!.IsAuthenticated);
        http.HttpContext = null;
        Assert.False(accessor.Principal.Identity!.IsAuthenticated);
    }

    [Fact]
    public void Rules_bind_from_configuration()
    {
        var configuration = new ConfigurationBuilder().AddInMemoryCollection(new Dictionary<string, string?>
        {
            ["OfficeAgent:TrustEasyAuthPrincipal"] = "true",
            ["OfficeAgent:AccessRules:0:ConnectionId"] = "contracts",
            ["OfficeAgent:AccessRules:0:ReadGroups:0"] = "legal-readers",
            ["OfficeAgent:AccessRules:0:WriteGroups:0"] = "legal-editors",
            ["OfficeAgent:Receipts:StoreUri"] = "https://account.blob.core.windows.net/receipts"
        }).Build();

        var options = OfficeAgentConfiguration.Bind(configuration);

        var rule = Assert.Single(options.AccessRules);
        Assert.Equal("contracts", rule.ConnectionId);
        Assert.Equal(new[] { "legal-readers" }, rule.ReadGroups);
        Assert.Equal(new[] { "legal-editors" }, rule.WriteGroups);
        Assert.True(options.TrustEasyAuthPrincipal);
        Assert.Equal("https://account.blob.core.windows.net/receipts", options.Receipts.StoreUri);
        Assert.NotNull(OfficeAgentMcpServer.AccessFor(options).Policy);
        Assert.Null(OfficeAgentMcpServer.AccessFor(new OfficeAgentMcpOptions()).Policy);
    }

    private static ClaimsPrincipal User(params (string Type, string Value)[] claims) =>
        new(new ClaimsIdentity(claims.Select(c => new Claim(c.Type, c.Value)), "test"));

    private static string Header(params (string Type, string Value)[] claims) =>
        Convert.ToBase64String(Encoding.UTF8.GetBytes(JsonSerializer.Serialize(new
        {
            auth_typ = "aad",
            claims = claims.Select(c => new { typ = c.Type, val = c.Value }),
            name_typ = "name",
            role_typ = "roles"
        })));
}
