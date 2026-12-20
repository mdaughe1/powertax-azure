#!/usr/bin/env bash
# Let a Power Tax site keep client documents in the firm's own Dropbox.
#   bash scripts/connect-dropbox.sh                 (the firm's site, resource group rg-powertax)
#   RG=rg-pt-<name> bash scripts/connect-dropbox.sh (a client's own site)
# Before running it, make a Dropbox app (once per firm):
#   1. https://www.dropbox.com/developers/apps -> Create app -> Scoped access -> "App folder" (recommended) or "Full Dropbox" -> name it e.g. "Power Tax <firm>".
#   2. Permissions tab: tick files.metadata.read, files.metadata.write, files.content.read, files.content.write, account_info.read,
#      sharing.read and sharing.write (to share each client's folder with them) -> Submit. Choose "Full Dropbox" in step 1 if clients
#      get their own shared folders (Administrator > Firm > Client connection > Dropbox). If you connected before adding the sharing
#      permissions, click Disconnect and Connect Dropbox again so the new permissions apply.
#   3. Settings tab: under OAuth 2 "Redirect URIs" add the address this script prints, then copy the App key and App secret.
# The administrator then connects in Power Tax: Administrator > Firm > File storage > Dropbox > Connect Dropbox.
set -euo pipefail
RG="${RG:-rg-powertax}"
FUNC=$(az functionapp list -g "$RG" --query "[0].name" -o tsv)
SWA=$(az staticwebapp list -g "$RG" --query "[0].defaultHostname" -o tsv)
[ -n "$FUNC" ] && [ -n "$SWA" ] || { echo "Couldn't find the Power Tax site in $RG."; exit 1; }
SITE="https://$SWA"
echo "Power Tax site: $SITE"
echo "Add this Redirect URI to your Dropbox app (Settings tab):"
echo "    $SITE/api/storage/dropbox/callback"
echo
read -rp  "Dropbox App key: " KEY
read -rsp "Dropbox App secret (hidden): " SECRET; echo
[ -n "$KEY" ] && [ -n "$SECRET" ] || { echo "Both are needed."; exit 1; }
az functionapp config appsettings set -n "$FUNC" -g "$RG" -o none --settings DROPBOX_APP_KEY="$KEY" DROPBOX_APP_SECRET="$SECRET" SITE_URL="$SITE"
unset SECRET
echo "Done. In Power Tax go to Administrator > Firm > Client connection (client folders) or File storage (Power Tax documents) and click Connect Dropbox."
