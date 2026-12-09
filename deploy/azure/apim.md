# Azure API Management in front

Put API Management between Copilot Studio (or any MCP client) and the server when you want one
gateway for every AI tool, per-user rate limits, or a server with no public endpoint
(`internalOnly`). The server needs nothing different: API Management forwards the caller's
token, and Container Apps authentication still validates it.

## Network

- **Public server:** API Management calls the server's `serverUrl` like any client.
- **Server in your network:** deploy with `infrastructureSubnetId` and `internalOnly`, and give
  API Management a route into that network (an API Management tier with virtual network
  support, in the same or a peered network). Its own endpoint stays public, so Copilot Studio
  and Microsoft 365 Copilot can reach it.

## The API

Create an HTTP API whose backend is the server's `serverUrl`, with the operations MCP uses on
`/`:

| Method | Used for |
| --- | --- |
| `POST /` | Every JSON-RPC request |
| `GET /` | The server-to-client event stream |
| `DELETE /` | Ending an MCP session |

Leave headers alone: `Authorization` must reach the server unchanged, because the server
exchanges it for the user's Graph access, and with one instance the `Mcp-Session-Id` header
carries the session. API Management also offers MCP-specific features for exposing an existing
MCP server; the same policies apply.

## Policy

```xml
<policies>
  <inbound>
    <base />
    <!-- Optional: refuse bad tokens at the edge as well. Container Apps checks them again. -->
    <validate-jwt header-name="Authorization" failed-validation-httpcode="401" output-token-variable-name="jwt">
      <openid-config url="https://login.microsoftonline.com/{tenant-id}/v2.0/.well-known/openid-configuration" />
      <audiences>
        <audience>api://{api-client-id}</audience>
        <audience>{api-client-id}</audience>
      </audiences>
    </validate-jwt>
    <!-- Per user: 60 calls a minute. -->
    <rate-limit-by-key calls="60" renewal-period="60"
      counter-key="@(((Jwt)context.Variables["jwt"]).Claims.GetValueOrDefault("oid", "anonymous"))" />
  </inbound>
  <backend>
    <!-- Streamed responses must not be buffered. -->
    <forward-request timeout="300" buffer-response="false" />
  </backend>
  <outbound>
    <base />
  </outbound>
  <on-error>
    <base />
  </on-error>
</policies>
```

Do not log request or response bodies in API Management diagnostics: they carry document text
and, for inline content tools, whole documents.

## Connect the client

Give Copilot Studio the API Management URL as the server URL. Everything else in the MCP wizard
(client id, secret, authorization and token URLs, scopes) stays as the setup script printed it:
the token is still issued for the API app, and API Management only passes it on.
