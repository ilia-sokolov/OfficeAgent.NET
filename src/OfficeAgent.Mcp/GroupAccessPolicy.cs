using System.Security.Claims;
using System.Text;
using System.Text.Json;
using Microsoft.AspNetCore.Http;
using OfficeAgent.AgentFramework;

namespace OfficeAgent.Mcp;

/// <summary>
/// Connection access from configuration: each rule names the Entra groups or app roles that may
/// read a connection and those that may also write to it. Once any rule exists, a connection
/// with no rule of its own and no <c>*</c> rule is closed.
/// </summary>
internal sealed class GroupAccessPolicy : IConnectionAccessPolicy
{
    private const string AnyConnection = "*";
    private readonly Dictionary<string, Rule> _rules;

    internal GroupAccessPolicy(IEnumerable<ConnectionAccessRuleOptions> rules)
    {
        _rules = new Dictionary<string, Rule>(StringComparer.Ordinal);
        foreach (var rule in rules)
        {
            var id = rule.ConnectionId?.Trim() ?? string.Empty;
            if (id.Length == 0)
                throw new InvalidOperationException("An OfficeAgent:AccessRules entry has no ConnectionId. Name a connection or use *.");
            if (_rules.ContainsKey(id))
                throw new InvalidOperationException($"OfficeAgent:AccessRules names connection '{id}' twice. Merge the two rules.");
            _rules[id] = new Rule(Clean(rule.ReadGroups), Clean(rule.WriteGroups));
        }
    }

    public ValueTask<bool> IsAllowedAsync(
        ClaimsPrincipal principal,
        string connectionId,
        ConnectionCapability capability,
        CancellationToken cancellationToken = default)
    {
        if (principal?.Identity?.IsAuthenticated != true) return new(false);
        if (!_rules.TryGetValue(connectionId ?? string.Empty, out var rule) &&
            !_rules.TryGetValue(AnyConnection, out rule))
            return new(false);

        var held = principal.Claims
            .Where(c => c.Type is "groups" or "roles" or ClaimTypes.Role)
            .Select(c => c.Value)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var writes = rule.Write.Overlaps(held);
        return new(capability is ConnectionCapability.Read or ConnectionCapability.Register
            ? writes || rule.Read.Overlaps(held)
            : writes);
    }

    private static HashSet<string> Clean(IEnumerable<string>? values) =>
        (values ?? Array.Empty<string>())
            .Select(v => v?.Trim() ?? string.Empty)
            .Where(v => v.Length > 0)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

    private sealed record Rule(HashSet<string> Read, HashSet<string> Write);
}

/// <summary>
/// The signed-in user as Easy Auth (Azure Container Apps or App Service authentication) reports
/// them in <c>X-MS-CLIENT-PRINCIPAL</c>: base64 JSON with the validated token's claims. Easy
/// Auth removes the header from incoming requests, so it can be trusted only behind Easy Auth.
/// </summary>
internal sealed class EasyAuthPrincipalAccessor : ITrustedPrincipalAccessor
{
    internal const string HeaderName = "X-MS-CLIENT-PRINCIPAL";
    private static readonly ClaimsPrincipal Anonymous = new(new ClaimsIdentity());
    private readonly IHttpContextAccessor _http;

    internal EasyAuthPrincipalAccessor(IHttpContextAccessor http) =>
        _http = http ?? throw new ArgumentNullException(nameof(http));

    public ClaimsPrincipal Principal =>
        _http.HttpContext?.Request.Headers[HeaderName].ToString() is { Length: > 0 } header
            ? Parse(header)
            : Anonymous;

    /// <summary>Reads the header; anything malformed is an anonymous caller.</summary>
    internal static ClaimsPrincipal Parse(string header)
    {
        try
        {
            using var json = JsonDocument.Parse(Encoding.UTF8.GetString(Convert.FromBase64String(header)));
            var root = json.RootElement;
            if (!root.TryGetProperty("claims", out var claims) || claims.ValueKind != JsonValueKind.Array) return Anonymous;
            var list = new List<Claim>();
            foreach (var claim in claims.EnumerateArray())
            {
                if (claim.ValueKind != JsonValueKind.Object) continue;
                if (claim.TryGetProperty("typ", out var typ) && typ.ValueKind == JsonValueKind.String &&
                    claim.TryGetProperty("val", out var val) && val.ValueKind == JsonValueKind.String)
                    list.Add(new Claim(typ.GetString()!, val.GetString()!));
            }
            if (list.Count == 0) return Anonymous;
            var scheme = root.TryGetProperty("auth_typ", out var auth) && auth.ValueKind == JsonValueKind.String
                ? auth.GetString()
                : "EasyAuth";
            return new ClaimsPrincipal(new ClaimsIdentity(list, string.IsNullOrEmpty(scheme) ? "EasyAuth" : scheme, "name", "roles"));
        }
        catch (Exception ex) when (ex is FormatException or JsonException or DecoderFallbackException)
        {
            return Anonymous;
        }
    }
}
