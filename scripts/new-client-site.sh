#!/usr/bin/env bash
# Create a private Power Tax site for one Power Firm client account. Everything is separate from the firm's own site and
# from every other client: its own resource group, database (Cosmos DB), file storage, backup storage, server and web
# address, and its own Power Firm key. Usage (Azure Cloud Shell, from the powertax-azure folder):
#
#   bash scripts/new-client-site.sh <short-name> <power-firm-account-code>
#   e.g.  bash scripts/new-client-site.sh smithcpa ACC-1042
#
# It asks for the site's Power Firm key (shown once in Power Firm when you add the site) without echoing it.
# Optional: LOCATION=eastus2  PORTAL_URL=https://…  PORTAL_APP=tax  OWNER_EMAILS="support@mldcpafirm.com"
#           AI_FROM_RG=rg-powertax (copy the AI key from the firm's site; default)
set -euo pipefail
cd "$(dirname "$0")/.."
NAME=$(echo "${1:-}" | tr 'A-Z' 'a-z' | tr -cd 'a-z0-9'); ACCOUNT="${2:-}"
[ -n "$NAME" ] && [ -n "$ACCOUNT" ] || { echo "Usage: bash scripts/new-client-site.sh <short-name> <power-firm-account-code>"; exit 1; }
[ ${#NAME} -le 12 ] || { echo "Keep the short name to 12 letters or digits."; exit 1; }
LOCATION="${LOCATION:-eastus2}"
RG="rg-pt-$NAME"
SUFFIX=$(openssl rand -hex 3)
STG="pt${NAME}${SUFFIX}"; COSMOS="pt-${NAME}-${SUFFIX}"; FUNC="pt-${NAME}-api-${SUFFIX}"; SWA="pt-${NAME}"
[ -n "${PORTAL_URL:-}" ] || read -rp "Power Firm portal address (e.g. https://powerfirm.example.com): " PORTAL_URL
read -rsp "This site's Power Firm key (from Power Firm › Apps › Power Tax site for $ACCOUNT): " PORTAL_KEY; echo
[ ${#PORTAL_KEY} -ge 24 ] || { echo "That key looks too short."; exit 1; }

echo "1/7 Resource group $RG ($LOCATION)"
az group create -n "$RG" -l "$LOCATION" --tags app=powertax site=client account="$ACCOUNT" -o none
echo "2/7 Storage account $STG (documents, backups, IRS forms)"
az storage account create -n "$STG" -g "$RG" -l "$LOCATION" --sku Standard_LRS --kind StorageV2 --min-tls-version TLS1_2 --allow-blob-public-access false -o none
STG_CS=$(az storage account show-connection-string -n "$STG" -g "$RG" --query connectionString -o tsv)
echo "3/7 Database $COSMOS (Cosmos DB serverless – takes a few minutes)"
az cosmosdb create -n "$COSMOS" -g "$RG" --locations regionName="$LOCATION" --capabilities EnableServerless --default-consistency-level Session -o none
COSMOS_CS=$(az cosmosdb keys list -n "$COSMOS" -g "$RG" --type connection-strings --query "connectionStrings[0].connectionString" -o tsv)
echo "4/7 Server $FUNC (Azure Functions, Node 20)"
az functionapp create -g "$RG" -n "$FUNC" --storage-account "$STG" --flexconsumption-location "$LOCATION" --runtime node --runtime-version 20 -o none
AI_KEY=$(az functionapp config appsettings list -g "${AI_FROM_RG:-rg-powertax}" -n "$(az functionapp list -g "${AI_FROM_RG:-rg-powertax}" --query "[0].name" -o tsv)" --query "[?name=='ANTHROPIC_API_KEY'].value | [0]" -o tsv 2>/dev/null || true)
az functionapp config appsettings set -g "$RG" -n "$FUNC" -o none --settings \
  STORE_DRIVER=cosmos COSMOS_CONNECTION_STRING="$COSMOS_CS" COSMOS_DATABASE=powertax STORAGE_CONNECTION_STRING="$STG_CS" \
  PORTAL_URL="$PORTAL_URL" PORTAL_KEY="$PORTAL_KEY" PORTAL_ACCOUNT="$ACCOUNT" PORTAL_APP="${PORTAL_APP:-tax}" SESSION_SECRET="$(openssl rand -hex 32)" \
  AI_TIME_LIMIT_SECONDS=600 BACKUP_RETAIN_DAYS=30 OWNER_EMAILS="${OWNER_EMAILS:-}" ${AI_KEY:+ANTHROPIC_API_KEY="$AI_KEY"}
unset PORTAL_KEY AI_KEY COSMOS_CS STG_CS
echo "5/7 Web site $SWA (Static Web Apps Standard)"
az staticwebapp create -n "$SWA" -g "$RG" -l eastus2 --sku Standard -o none 2>/dev/null || { SWA="pt-${NAME}-${SUFFIX}"; az staticwebapp create -n "$SWA" -g "$RG" -l eastus2 --sku Standard -o none; }
az staticwebapp backends link -n "$SWA" -g "$RG" --backend-resource-id "$(az functionapp show -g "$RG" -n "$FUNC" --query id -o tsv)" --backend-region "$LOCATION" -o none
echo "6/7 Publishing Power Tax"
RG="$RG" bash scripts/update.sh
HOST=$(az staticwebapp show -n "$SWA" -g "$RG" --query defaultHostname -o tsv)
echo "7/7 Checking"
curl -fsS "https://$HOST/api/portal/info" && echo
echo
echo "Done. Power Tax for $ACCOUNT:  https://$HOST"
echo "In Power Firm, set this site's sign-in address to:  https://$HOST/api/portal/signin"
echo "People and administrators come from Power Firm (People) for account $ACCOUNT. Optional: Teams sync – RG=$RG bash scripts/setup-teams.sh"
