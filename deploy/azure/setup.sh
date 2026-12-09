#!/usr/bin/env bash
# Sets up OfficeAgent for Copilot Studio in one run: the Entra app registrations, admin consent,
# the Azure deployment, and the values to paste into Copilot Studio's MCP wizard.
#
# Needs the Azure CLI (az), signed in with `az login` as someone who can create app
# registrations and deploy to the subscription. Granting admin consent needs a Global,
# Application or Cloud Application Administrator; without one, the script prints the consent
# link to send to one. Runs in Azure Cloud Shell as it is.
#
#   ./setup.sh --resource-group officeagent --location westeurope \
#       --output-folder "https://contoso.sharepoint.com/sites/legal/Shared Documents/OfficeAgent" \
#       --templates-folder "https://contoso.sharepoint.com/sites/brand/Templates"
#
#   ./setup.sh --resource-group officeagent --location westeurope --dry-run
#       prints every command it would run, and changes nothing.
#
#   ./setup.sh --resource-group officeagent --location westeurope #       --credential-type ManagedIdentity --max-replicas 3 --keep-receipts --application-insights
#       no secret on the API app (a federated credential trusts the server's managed identity),
#       three instances, every write's receipt kept unchangeable, a trace span per tool call.
#
# Running it again reuses the app registrations it created and redeploys with the new
# parameters. Each run adds a client secret to the Copilot Studio app, and to the API app
# unless --credential-type ManagedIdentity is used; delete old ones under Certificates & secrets.
# --max-replicas above 1 and --keep-receipts give the server's managed identity access to the
# storage account, which needs Owner or User Access Administrator on the resource group.
set -euo pipefail

resource_group=""
location=""
name="officeagent"
tool_profile="Copilot"
output_folder=""
templates_folder=""
graph_base_url="https://graph.microsoft.com/v1.0"
revision_author_from_actor="false"
extra_audiences=()
credential_type="ClientSecret"
max_replicas=1
keep_receipts="false"
application_insights="false"
require_sensitivity_label="false"
dry_run=0

usage() {
  sed -n '2,19p' "$0" | sed 's/^# \{0,1\}//'
  echo
  echo "Options: --resource-group NAME --location REGION [--name NAME] [--tool-profile Copilot|Full]"
  echo "         [--output-folder URL] [--templates-folder URL] [--graph-base-url URL]"
  echo "         [--extra-audience AUDIENCE]... [--revision-author-from-actor]"
  echo "         [--credential-type ClientSecret|ManagedIdentity] [--max-replicas 1-10] [--keep-receipts]"
  echo "         [--application-insights] [--require-sensitivity-label] [--dry-run]"
}

while [ $# -gt 0 ]; do
  case "$1" in
    --resource-group) resource_group="$2"; shift 2 ;;
    --location) location="$2"; shift 2 ;;
    --name) name="$2"; shift 2 ;;
    --tool-profile) tool_profile="$2"; shift 2 ;;
    --output-folder) output_folder="$2"; shift 2 ;;
    --templates-folder) templates_folder="$2"; shift 2 ;;
    --graph-base-url) graph_base_url="$2"; shift 2 ;;
    --extra-audience) extra_audiences+=("$2"); shift 2 ;;
    --revision-author-from-actor) revision_author_from_actor="true"; shift ;;
    --credential-type) credential_type="$2"; shift 2 ;;
    --max-replicas) max_replicas="$2"; shift 2 ;;
    --keep-receipts) keep_receipts="true"; shift ;;
    --application-insights) application_insights="true"; shift ;;
    --require-sensitivity-label) require_sensitivity_label="true"; shift ;;
    --dry-run) dry_run=1; shift ;;
    -h|--help) usage; exit 0 ;;
    *) echo "Unknown option $1" >&2; usage >&2; exit 2 ;;
  esac
done

if [ -z "$resource_group" ] || [ -z "$location" ]; then
  usage >&2
  exit 2
fi
case "$tool_profile" in Copilot|Full) ;; *) echo "--tool-profile is Copilot or Full" >&2; exit 2 ;; esac
case "$credential_type" in ClientSecret|ManagedIdentity) ;; *) echo "--credential-type is ClientSecret or ManagedIdentity" >&2; exit 2 ;; esac
case "$max_replicas" in [1-9]|10) ;; *) echo "--max-replicas is a number from 1 to 10" >&2; exit 2 ;; esac

graph_app_id="00000003-0000-0000-c000-000000000000"
graph_root="${graph_base_url%/}"
graph_root="${graph_root%/v1.0}"
template="$(cd "$(dirname "$0")" && pwd)/main.bicep"
work="$(mktemp -d)"
trap 'rm -rf "$work"' EXIT
placeholder="00000000-0000-0000-0000-000000000000"

# Runs az, or prints the command in a dry run and stands in a placeholder for its output.
az_run() {
  if [ "$dry_run" = 1 ]; then
    echo "[dry run] az $*" >&2
    echo "$placeholder"
    return 0
  fi
  az "$@"
}

# Reads with az; a dry run reads nothing.
az_read() {
  if [ "$dry_run" = 1 ]; then return 0; fi
  az "$@"
}

new_guid() {
  if command -v uuidgen >/dev/null 2>&1; then uuidgen | tr 'A-Z' 'a-z'
  elif [ -r /proc/sys/kernel/random/uuid ]; then cat /proc/sys/kernel/random/uuid
  else python3 -c 'import uuid; print(uuid.uuid4())'
  fi
}

app_for() {
  local display_name="$1" existing
  existing="$(az_read ad app list --display-name "$display_name" --query '[0].appId' -o tsv)"
  if [ -n "$existing" ]; then
    echo "Reusing app registration $display_name ($existing)." >&2
    echo "$existing"
    return
  fi
  echo "Creating app registration $display_name." >&2
  az_run ad app create --display-name "$display_name" --sign-in-audience AzureADMyOrg --query appId -o tsv
}

ensure_service_principal() {
  local existing
  existing="$(az_read ad sp list --filter "appId eq '$1'" --query '[0].id' -o tsv)"
  if [ -z "$existing" ]; then az_run ad sp create --id "$1" --query id -o tsv >/dev/null; fi
}

graph_scope_id() {
  if [ "$dry_run" = 1 ]; then echo "$placeholder"; return; fi
  local id
  id="$(az ad sp show --id "$graph_app_id" --query "oauth2PermissionScopes[?value=='$1'].id | [0]" -o tsv)"
  if [ -z "$id" ]; then echo "Microsoft Graph has no delegated permission named $1 in this cloud." >&2; exit 1; fi
  echo "$id"
}

patch_application() {
  az_run rest --method PATCH --uri "$graph_root/v1.0/applications/$1" \
    --headers Content-Type=application/json --body "@$2" >/dev/null
}

if [ "$dry_run" = 0 ] && ! command -v az >/dev/null 2>&1; then
  echo "The Azure CLI (az) is not installed. See https://learn.microsoft.com/cli/azure/install-azure-cli" >&2
  exit 1
fi

tenant_id="$(az_run account show --query tenantId -o tsv)"
if [ "$dry_run" = 1 ]; then
  login_endpoint="https://login.microsoftonline.com/"
else
  login_endpoint="$(az cloud show --query endpoints.activeDirectory -o tsv)"
fi
login_endpoint="${login_endpoint%/}/"

# 1. The middle-tier API app: v2 tokens, the access_as_user scope, Graph delegated permissions.
api_app_id="$(app_for "$name-api")"
api_object_id="$(az_run ad app show --id "$api_app_id" --query id -o tsv)"
scope_id="$(az_read ad app show --id "$api_app_id" --query "api.oauth2PermissionScopes[?value=='access_as_user'].id | [0]" -o tsv)"
if [ -z "$scope_id" ]; then scope_id="$(new_guid)"; fi
files_scope="$(graph_scope_id Files.ReadWrite.All)"
user_scope="$(graph_scope_id User.Read)"

scope_json=$(cat <<EOF
{
  "id": "$scope_id",
  "value": "access_as_user",
  "type": "User",
  "isEnabled": true,
  "adminConsentDisplayName": "Edit documents as the signed-in user",
  "adminConsentDescription": "Lets OfficeAgent read and edit the documents the signed-in user can open in SharePoint and OneDrive, as that user.",
  "userConsentDisplayName": "Edit your documents",
  "userConsentDescription": "Lets OfficeAgent read and edit documents you can open, as you."
}
EOF
)
cat > "$work/api.json" <<EOF
{
  "identifierUris": ["api://$api_app_id"],
  "api": { "requestedAccessTokenVersion": 2, "oauth2PermissionScopes": [ $scope_json ] },
  "requiredResourceAccess": [
    { "resourceAppId": "$graph_app_id", "resourceAccess": [
      { "id": "$files_scope", "type": "Scope" },
      { "id": "$user_scope", "type": "Scope" }
    ] }
  ]
}
EOF
patch_application "$api_object_id" "$work/api.json"
ensure_service_principal "$api_app_id"
# With a managed identity the API app gets a federated credential after the deployment instead.
api_secret=""
if [ "$credential_type" = ClientSecret ]; then
  api_secret="$(az_run ad app credential reset --id "$api_app_id" --append --display-name officeagent-obo --years 1 --query password -o tsv)"
fi

# 2. The app Copilot Studio signs users in with. It may ask for access_as_user and nothing else.
client_app_id="$(app_for "$name-copilot-studio")"
client_object_id="$(az_run ad app show --id "$client_app_id" --query id -o tsv)"
cat > "$work/client.json" <<EOF
{ "requiredResourceAccess": [ { "resourceAppId": "$api_app_id", "resourceAccess": [ { "id": "$scope_id", "type": "Scope" } ] } ] }
EOF
patch_application "$client_object_id" "$work/client.json"
ensure_service_principal "$client_app_id"
client_secret="$(az_run ad app credential reset --id "$client_app_id" --append --display-name copilot-studio --years 1 --query password -o tsv)"

# Users are not asked to consent to the API when they sign in through the Copilot Studio app.
# The whole api object is sent again: a PATCH replaces it, so a partial one would drop the scope.
cat > "$work/preauthorized.json" <<EOF
{
  "api": {
    "requestedAccessTokenVersion": 2,
    "oauth2PermissionScopes": [ $scope_json ],
    "preAuthorizedApplications": [ { "appId": "$client_app_id", "delegatedPermissionIds": ["$scope_id"] } ]
  }
}
EOF
patch_application "$api_object_id" "$work/preauthorized.json"

# 3. Admin consent for the Graph permissions.
consented=1
if [ "$dry_run" = 1 ]; then
  echo "[dry run] az ad app permission admin-consent --id $api_app_id" >&2
elif ! az ad app permission admin-consent --id "$api_app_id" 2>/dev/null; then
  consented=0
  echo "Admin consent for $api_app_id needs an administrator. Send them this link:" >&2
  echo "  ${login_endpoint}${tenant_id}/adminconsent?client_id=$api_app_id" >&2
fi

# 4. The deployment. The API secret goes straight into it and is never printed.
az_run group create --name "$resource_group" --location "$location" --query id -o tsv >/dev/null
json_string() { python3 -c 'import json, sys; print(json.dumps(sys.argv[1]))' "$1"; }
json_list() { python3 -c 'import json, sys; print(json.dumps(sys.argv[1:]))' "$@"; }
cat > "$work/parameters.json" <<EOF
{
  "\$schema": "https://schema.management.azure.com/schemas/2019-04-01/deploymentParameters.json#",
  "contentVersion": "1.0.0.0",
  "parameters": {
    "name": { "value": $(json_string "$name") },
    "apiClientId": { "value": "$api_app_id" },
    "apiClientSecret": { "value": $(json_string "$api_secret") },
    "toolProfile": { "value": "$tool_profile" },
    "outputFolder": { "value": $(json_string "$output_folder") },
    "templatesFolder": { "value": $(json_string "$templates_folder") },
    "graphBaseUrl": { "value": $(json_string "$graph_base_url") },
    "extraAudiences": { "value": $(json_list ${extra_audiences[@]+"${extra_audiences[@]}"}) },
    "revisionAuthorFromActor": { "value": $revision_author_from_actor },
    "credentialType": { "value": "$credential_type" },
    "maxReplicas": { "value": $max_replicas },
    "keepReceipts": { "value": $keep_receipts },
    "applicationInsights": { "value": $application_insights },
    "requireSensitivityLabel": { "value": $require_sensitivity_label }
  }
}
EOF
outputs="$(az_run deployment group create --resource-group "$resource_group" --name officeagent-setup \
  --template-file "$template" --parameters "@$work/parameters.json" --query properties.outputs -o json)"
# The parameter file holds the API secret: remove it as soon as the deployment has it.
rm -f "$work/parameters.json"

if [ "$dry_run" = 1 ]; then
  server_url="https://<server>/"
  authorization_url="<authorization-url>"
  token_url="<token-url>"
  scopes="api://$api_app_id/access_as_user openid profile offline_access"
  fc_issuer="<issuer>"
  fc_subject="<managed-identity-object-id>"
  fc_audience="api://AzureADTokenExchange"
else
  output() { python3 -c 'import json, sys; print(json.load(sys.stdin)[sys.argv[1]]["value"])' "$1" <<<"$outputs"; }
  server_url="$(output serverUrl)"
  authorization_url="$(output authorizationUrl)"
  token_url="$(output tokenUrl)"
  scopes="$(output scopes)"
  fc_issuer="$(output federatedCredentialIssuer)"
  fc_subject="$(output federatedCredentialSubject)"
  fc_audience="$(output federatedCredentialAudience)"
fi

# With a managed identity: the API app trusts tokens the deployment's identity gets, in place
# of a secret. Added once; a rerun with the same identity finds it.
if [ "$credential_type" = ManagedIdentity ]; then
  existing=""
  if [ "$dry_run" != 1 ]; then
    existing="$(az ad app federated-credential list --id "$api_app_id" --query "[?subject=='$fc_subject'].name | [0]" -o tsv)"
  fi
  if [ -z "$existing" ]; then
    cat > "$work/federated.json" <<EOF
{
  "name": $(json_string "$name-managed-identity"),
  "issuer": $(json_string "$fc_issuer"),
  "subject": $(json_string "$fc_subject"),
  "audiences": [ $(json_string "$fc_audience") ],
  "description": "The OfficeAgent server proves it is this app with its managed identity."
}
EOF
    az_run ad app federated-credential create --id "$api_app_id" --parameters "@$work/federated.json" --query name -o tsv >/dev/null
  fi
fi

cat <<EOF

OfficeAgent is deployed. In Copilot Studio, open your agent > Tools > Add a tool > New tool > Model Context Protocol, and enter:

  Server name         OfficeAgent
  Server description  Edits and creates Word, PowerPoint and Excel documents in SharePoint and OneDrive
  Server URL          $server_url
  Authentication      OAuth 2.0 > Manual
  Client ID           $client_app_id
  Client secret       $client_secret
  Authorization URL   $authorization_url
  Token URL           $token_url
  Refresh URL         $token_url
  Scopes              $scopes

The client secret is shown once. Paste it into the wizard; it is not stored anywhere else.
After you select Create, copy the Redirect URL the wizard shows and run:

  az ad app update --id $client_app_id --web-redirect-uris <redirect-url>

EOF
if [ "$consented" = 0 ]; then echo "Then ask an administrator to open the consent link above."; fi
