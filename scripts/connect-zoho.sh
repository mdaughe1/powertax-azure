#!/usr/bin/env bash
# Let a Power Tax site keep client folders in the firm's Zoho WorkDrive (Administrator > Firm > Client connection > Zoho WorkDrive).
#   bash scripts/connect-zoho.sh                   (the firm's site, resource group rg-powertax)
#   RG=rg-pt-<name> bash scripts/connect-zoho.sh   (a client's own site)
#   ZOHO_ACCOUNTS=https://accounts.zoho.eu bash scripts/connect-zoho.sh   (Zoho accounts outside the US: .eu, .in, .com.au, .jp, .ca)
# Before running it, register Power Tax with Zoho (once per firm), signed in with the firm's Zoho account:
#   1. https://api-console.zoho.com -> Add Client -> "Server-based Applications".
#   2. Client name "Power Tax", Homepage URL = the site address this script prints, Authorized Redirect URI = the callback it prints.
#   3. Create, then copy the Client ID and Client Secret.
# The administrator then connects in Power Tax: Administrator > Firm > Client connection > Zoho WorkDrive > Connect Zoho WorkDrive.
# Sharing roles: Power Tax shares each client's folder with the role in ZOHO_EDITOR_ROLE (default 3). If clients can't upload,
# check the role ids in Zoho's WorkDrive API documentation (Permissions) and set ZOHO_EDITOR_ROLE in the Function App settings.
set -euo pipefail
RG="${RG:-rg-powertax}"
ACC="${ZOHO_ACCOUNTS:-https://accounts.zoho.com}"
FUNC=$(az functionapp list -g "$RG" --query "[0].name" -o tsv)
SWA=$(az staticwebapp list -g "$RG" --query "[0].defaultHostname" -o tsv)
[ -n "$FUNC" ] && [ -n "$SWA" ] || { echo "Couldn't find the Power Tax site in $RG."; exit 1; }
SITE="https://$SWA"
echo "Power Tax site (Homepage URL): $SITE"
echo "Authorized Redirect URI:       $SITE/api/workspace/zoho/callback"
echo
read -rp  "Zoho Client ID: " ID
read -rsp "Zoho Client Secret (hidden): " SECRET; echo
[ -n "$ID" ] && [ -n "$SECRET" ] || { echo "Both are needed."; exit 1; }
az functionapp config appsettings set -n "$FUNC" -g "$RG" -o none --settings ZOHO_CLIENT_ID="$ID" ZOHO_CLIENT_SECRET="$SECRET" ZOHO_ACCOUNTS="$ACC" SITE_URL="$SITE"
unset SECRET
echo "Done. In Power Tax go to Administrator > Firm > Client connection, choose Zoho WorkDrive and click Connect Zoho WorkDrive."
