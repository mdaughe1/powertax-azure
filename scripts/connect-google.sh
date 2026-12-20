#!/usr/bin/env bash
# Let a Power Tax site keep client folders in the firm's Google Drive (Administrator > Firm > Client connection > Google Drive).
#   bash scripts/connect-google.sh                 (the firm's site, resource group rg-powertax)
#   RG=rg-pt-<name> bash scripts/connect-google.sh (a client's own site)
# Before running it, make a Google OAuth client (once per firm), signed in to Google Cloud with the firm's Google account:
#   1. https://console.cloud.google.com -> create a project (e.g. "Power Tax") -> APIs & Services -> Library -> enable "Google Drive API".
#   2. OAuth consent screen: User type "Internal" if the firm uses Google Workspace (otherwise "External" and add the firm's
#      Google account under Test users). Add the scope .../auth/drive.
#   3. Credentials -> Create credentials -> OAuth client ID -> "Web application" -> under Authorized redirect URIs add the address
#      this script prints -> Create, then copy the Client ID and Client secret.
# The administrator then connects in Power Tax: Administrator > Firm > Client connection > Google Drive > Connect Google Drive.
set -euo pipefail
RG="${RG:-rg-powertax}"
FUNC=$(az functionapp list -g "$RG" --query "[0].name" -o tsv)
SWA=$(az staticwebapp list -g "$RG" --query "[0].defaultHostname" -o tsv)
[ -n "$FUNC" ] && [ -n "$SWA" ] || { echo "Couldn't find the Power Tax site in $RG."; exit 1; }
SITE="https://$SWA"
echo "Power Tax site: $SITE"
echo "Add this Authorized redirect URI to your Google OAuth client:"
echo "    $SITE/api/workspace/google/callback"
echo
read -rp  "Google Client ID: " ID
read -rsp "Google Client secret (hidden): " SECRET; echo
[ -n "$ID" ] && [ -n "$SECRET" ] || { echo "Both are needed."; exit 1; }
az functionapp config appsettings set -n "$FUNC" -g "$RG" -o none --settings GOOGLE_CLIENT_ID="$ID" GOOGLE_CLIENT_SECRET="$SECRET" SITE_URL="$SITE"
unset SECRET
echo "Done. In Power Tax go to Administrator > Firm > Client connection, choose Google Drive and click Connect Google Drive."
