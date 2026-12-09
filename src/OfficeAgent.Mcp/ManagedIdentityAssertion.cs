using Azure.Core;
using Azure.Identity;

namespace OfficeAgent.Mcp;

/// <summary>
/// A managed identity's token, presented to Entra as the client assertion of an app registration
/// that trusts the identity through a federated identity credential. No secret is stored.
/// </summary>
internal sealed class ManagedIdentityAssertion
{
    private readonly TokenCredential _credential;
    private readonly TokenRequestContext _request;

    internal ManagedIdentityAssertion(TokenCredential credential, string audience)
    {
        _credential = credential;
        _request = new TokenRequestContext(new[] { audience.TrimEnd('/') + "/.default" });
    }

    /// <summary>The assertion source a connection asks for, or null when it uses a client secret.</summary>
    internal static Func<CancellationToken, Task<string>>? For(SharePointConnectionOptions connection)
    {
        var identity = connection.ManagedIdentityClientId?.Trim();
        if (string.IsNullOrEmpty(identity)) return null;
        if (!string.IsNullOrWhiteSpace(connection.ClientSecret))
            throw new InvalidOperationException(
                $"SharePoint connection '{connection.ConnectionId}' sets both ClientSecret and ManagedIdentityClientId. " +
                "Set one: the managed identity replaces the secret.");
        if (string.IsNullOrWhiteSpace(connection.FederatedTokenAudience))
            throw new InvalidOperationException(
                $"SharePoint connection '{connection.ConnectionId}' has an empty FederatedTokenAudience.");

        var credential = string.Equals(identity, "system", StringComparison.OrdinalIgnoreCase)
            ? new ManagedIdentityCredential(ManagedIdentityId.SystemAssigned)
            : new ManagedIdentityCredential(ManagedIdentityId.FromUserAssignedClientId(identity));
        return new ManagedIdentityAssertion(credential, connection.FederatedTokenAudience).GetAsync;
    }

    /// <summary>A current token for the federation audience. Azure.Identity caches it until it nears expiry.</summary>
    internal async Task<string> GetAsync(CancellationToken cancellationToken)
    {
        var token = await _credential.GetTokenAsync(_request, cancellationToken).ConfigureAwait(false);
        return token.Token;
    }
}
