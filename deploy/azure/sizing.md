# Sizing and cost

What the [Azure deployment](README.md) runs, what it costs money for, and when to change it.
Prices change and differ by region, so this page names the meters; put them into the
[Azure pricing calculator](https://azure.microsoft.com/pricing/calculator/) for your region.

## What one instance is

Each instance is a Container Apps replica with 0.5 vCPU and 1 GiB of memory. A call reads the
document from SharePoint into memory, edits it there and writes it back, so memory, not CPU,
sets how much one instance takes on at once. A call holds the document, its parsed parts and the
result, several times the file's size while it runs; the server refuses a document over 100 MB
and one that expands past its [ingestion limits](../../docs/ingestion-limits.md).

Most of a call's time is waiting on Microsoft Graph and on the model, not on the server. Typical
contracts, decks and workbooks of a few megabytes leave one instance mostly idle.

## When to change it

| You see | Change |
| --- | --- |
| The first call after a quiet period is slow | Keep `minReplicas` at `1` (the default). `0` saves the idle cost and pays it back in a cold start of several seconds |
| Many people use it at once, or calls queue | Raise `maxReplicas` (2 to 10). Above 1 the server runs stateless and shares registrations through Blob Storage; Container Apps adds instances by concurrent requests |
| Out-of-memory restarts in the container logs, with large workbooks or image-heavy decks | Give each instance more memory: edit `resources` in `main.bicep` (for example `cpu: json('1.0')`, `memory: '2Gi'`; Container Apps pairs them) and redeploy |
| Calls refused because a document is too large | It is over the connection's 100 MB `MaximumBytes` or a package [ingestion limit](../../docs/ingestion-limits.md). Raise `MaximumBytes` with an `OfficeAgent__SharePointConnections__0__MaximumBytes` setting, and memory with it |

## What costs money

| Meter | Driven by | Notes |
| --- | --- | --- |
| Container Apps, consumption plan | vCPU-seconds and GiB-seconds while instances run; a lower idle rate while an instance waits for requests | The largest item. `minReplicas` `1` pays for one idle instance around the clock; a monthly free grant per subscription covers part of it |
| Log Analytics | Data ingested and retained | Container logs, 30 days. Request logs are small; Debug logging is off |
| Application Insights | Data ingested | Only with `applicationInsights`. One span per tool call, a few hundred bytes each |
| Storage account | Capacity and transactions | Kilobytes: the registration index, and one small blob per receipt with `keepReceipts` |
| Key Vault | Secret operations | Only with `keyVaultSecretUri`. Container Apps reads the secret, not each call |
| Managed identity, Easy Auth, federated credential | - | No charge |

Microsoft Graph calls made on behalf of users are not billed by Azure. SharePoint
[throttling](../../docs/mcp-server.md#sharepoint-operational-limits) applies per user and per
tenant; the server retries what Graph asks it to retry.

Copilot Studio and Microsoft 365 Copilot bill their own usage (messages or credits per tool
call) under their own licensing, separately from this deployment.

## Cheapest and most available

- **Lowest cost:** `minReplicas` `0`, `maxReplicas` `1`, no Application Insights, no receipts.
  The first call after idle is slow.
- **Always on, one region:** `minReplicas` `2`, `maxReplicas` `5` or more, so one instance can
  restart without an outage. For availability zones, the environment must be zone-redundant,
  which needs a virtual network (`infrastructureSubnetId`) and can only be chosen when the
  environment is created: add `zoneRedundant: true` to the environment in `main.bicep` before the
  first deployment.
