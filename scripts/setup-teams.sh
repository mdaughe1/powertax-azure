#!/usr/bin/env bash
# Turn on Teams & SharePoint sync for a Power Tax site: creates an app registration in the Microsoft 365 tenant you're
# signed in to, gives it read access to Teams and read/write access to files, grants admin consent, and stores its
# credentials in the site's Function App settings (GRAPH_TENANT_ID, GRAPH_CLIENT_ID, GRAPH_CLIENT_SECRET).
# Run by a Microsoft 365 Global Administrator of the tenant whose Teams the site should use:
#   bash scripts/setup-teams.sh                       (the firm's own site, rg-powertax)
#   RG=rg-pt-smithcpa bash scripts/setup-teams.sh     (a client's site – sign in to the client's tenant first: az login --tenant <their tenant>)
set -euo pipefail
RG="${RG:-rg-powertax}"
FUNC=$(az functionapp list -g "$RG" --query "[0].name" -o tsv)
[ -n "$FUNC" ] || { echo "Power Tax isn't deployed in $RG."; exit 1; }
TENANT=$(az account show --query tenantId -o tsv)
NAME="Power Tax Teams sync ($FUNC)"
APPID=$(az ad app list --display-name "$NAME" --query "[0].appId" -o tsv)
[ -n "$APPID" ] || APPID=$(az ad app create --display-name "$NAME" --sign-in-audience AzureADMyOrg --query appId -o tsv)
az ad sp show --id "$APPID" >/dev/null 2>&1 || az ad sp create --id "$APPID" -o none
GRAPH=00000003-0000-0000-c000-000000000000
# application permissions: Team.ReadBasic.All, Channel.ReadBasic.All, Files.ReadWrite.All, Sites.ReadWrite.All
ROLES="2280dda6-0bfd-44ee-a2f4-cb867cfc4c1e 59a6b24b-4225-4393-8165-ebaec5f55d7a 75359482-378d-4052-8f01-80520e7db3cd 9492366f-7969-46a4-8d15-ed1a20078fff"
# and ChannelMessage.Read.All, so Power Tax can read the client's replies to the organizer listing
CMR=$(az ad sp show --id $GRAPH --query "appRoles[?value=='ChannelMessage.Read.All'].id | [0]" -o tsv)
[ -n "$CMR" ] && ROLES="$ROLES $CMR"
for R in $ROLES; do az ad app permission add --id "$APPID" --api $GRAPH --api-permissions "$R=Role" -o none 2>/dev/null || true; done
SP=$(az ad sp show --id "$APPID" --query id -o tsv); GSP=$(az ad sp show --id $GRAPH --query id -o tsv)
for R in $ROLES; do
  az rest --method POST --url "https://graph.microsoft.com/v1.0/servicePrincipals/$GSP/appRoleAssignedTo" \
    --body "{\"principalId\":\"$SP\",\"resourceId\":\"$GSP\",\"appRoleId\":\"$R\"}" -o none 2>/dev/null || true   # already granted is fine
done
HAVE=$(az functionapp config appsettings list -g "$RG" -n "$FUNC" --query "[?name=='GRAPH_CLIENT_ID'].value | [0]" -o tsv)
if [ "$HAVE" = "$APPID" ] && [ -z "${RENEW:-}" ]; then
  echo "Permissions updated for $FUNC (tenant $TENANT). The existing secret was kept; run with RENEW=1 to replace it."; exit 0
fi
SECRET=$(az ad app credential reset --id "$APPID" --display-name "power-tax" --years 2 --query password -o tsv)
az functionapp config appsettings set -g "$RG" -n "$FUNC" -o none --settings GRAPH_TENANT_ID="$TENANT" GRAPH_CLIENT_ID="$APPID" GRAPH_CLIENT_SECRET="$SECRET"
unset SECRET
echo "Teams sync is on for $FUNC (tenant $TENANT). The secret was stored in the Function App only; it renews in 2 years – run this script again then."
