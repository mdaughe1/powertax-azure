#!/usr/bin/env bash
# Publish a new version of Power Tax (web app + API) to an existing Azure deployment.
# Usage (from the powertax-azure folder):  bash scripts/update.sh          (the firm's own site, resource group rg-powertax)
#                                          RG=rg-pt-smithcpa bash scripts/update.sh   (one client's site)
set -euo pipefail
cd "$(dirname "$0")/.."
RG="${RG:-rg-powertax}"
FUNC=$(az functionapp list -g "$RG" --query "[0].name" -o tsv)
SWA=$(az staticwebapp list -g "$RG" --query "[0].name" -o tsv)
[ -n "$FUNC" ] && [ -n "$SWA" ] || { echo "Power Tax isn't deployed in $RG."; exit 1; }
echo "Publishing the API to $FUNC…"
(cd api && npm ci --omit=dev --no-audit --no-fund && rm -f ../api.zip && zip -qr ../api.zip . -x "*.log")
az functionapp deployment source config-zip -g "$RG" -n "$FUNC" --src api.zip -o none
# Sign-in: a site with its own Microsoft 365 app registration (AAD_CLIENT_ID) only accepts that tenant's accounts
# (AAD_TENANT_ID, or the tenant you're signed in to). Other sites use Microsoft's standard sign-in, and the server
# lets in only people who are members of the site's Power Firm account.
cp app/staticwebapp.config.json /tmp/swa-config.json.bak
CID=$(az staticwebapp appsettings list -n "$SWA" -g "$RG" --query "properties.AAD_CLIENT_ID" -o tsv 2>/dev/null || true)
TID=$(az staticwebapp appsettings list -n "$SWA" -g "$RG" --query "properties.AAD_TENANT_ID" -o tsv 2>/dev/null || true)
[ -n "$TID" ] || TID=$(az account show --query tenantId -o tsv)
python3 - "$TID" "$CID" <<'PY'
import json,sys
p='app/staticwebapp.config.json';c=json.load(open(p))
if sys.argv[2]:
  c['auth']={'identityProviders':{'azureActiveDirectory':{'registration':{'openIdIssuer':f'https://login.microsoftonline.com/{sys.argv[1]}/v2.0','clientIdSettingName':'AAD_CLIENT_ID','clientSecretSettingName':'AAD_CLIENT_SECRET'}}}}
  print("Keeping firm-only Microsoft 365 sign-in")
else: c.pop('auth',None)
json.dump(c,open(p,'w'),indent=2)
PY
echo "Publishing the web app to $SWA…"
TOKEN=$(az staticwebapp secrets list -n "$SWA" -g "$RG" --query properties.apiKey -o tsv)
npx --yes @azure/static-web-apps-cli deploy ./app --deployment-token "$TOKEN" --env production
cp /tmp/swa-config.json.bak app/staticwebapp.config.json
echo "Updated: https://$(az staticwebapp show -n "$SWA" -g "$RG" --query defaultHostname -o tsv)"
