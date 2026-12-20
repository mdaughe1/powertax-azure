#!/usr/bin/env bash
# Connect Power Tax to Power Books (and optionally Power Audit) so business and nonprofit returns can pull their books.
# Creates a new shared key and stores it in both apps' settings – the key is never printed or saved anywhere else.
# Usage (Cloud Shell, from the unzipped PowerTax_Azure folder):
#   bash scripts/connect-books.sh                                   # Power Books (finds the ledgerdesk-* web app)
#   (Power Audit is found automatically as mldc-power-audit; or set POWERAUDIT_APP=<name>)
# Optional: RG=rg-powertax  POWERBOOKS_APP=<name>  POWERBOOKS_RG=<rg>  POWERAUDIT_RG=<rg>
set -euo pipefail
RG="${RG:-rg-powertax}"
FUNC=$(az functionapp list -g "$RG" --query "[0].name" -o tsv)
[ -n "$FUNC" ] || { echo "Power Tax isn't deployed in $RG."; exit 1; }
connect() { # $1 label  $2 web app name  $3 its resource group  $4 Power Tax setting prefix
  local host key
  host=$(az webapp show -n "$2" -g "$3" --query defaultHostName -o tsv)
  key=$(openssl rand -hex 24)
  az webapp config appsettings set -n "$2" -g "$3" --settings POWER_TAX_KEY="$key" -o none
  az functionapp config appsettings set -n "$FUNC" -g "$RG" --settings "${4}_URL=https://$host" "${4}_KEY=$key" -o none
  echo "Connected $1 ($host) to Power Tax."
}
PB="${POWERBOOKS_APP:-$(az webapp list --query "[?starts_with(name,'ledgerdesk')]|[0].name" -o tsv)}"
if [ -n "$PB" ]; then
  PBRG="${POWERBOOKS_RG:-$(az webapp list --query "[?name=='$PB']|[0].resourceGroup" -o tsv)}"
  connect "Power Books" "$PB" "$PBRG" POWERBOOKS
else echo "Power Books web app not found (set POWERBOOKS_APP=<name>)."; fi
PA="${POWERAUDIT_APP:-$(az webapp list --query "[?name=='mldc-power-audit']|[0].name" -o tsv)}"
if [ -n "$PA" ]; then
  PARG="${POWERAUDIT_RG:-$(az webapp list --query "[?name=='$PA']|[0].resourceGroup" -o tsv)}"
  connect "Power Audit" "$PA" "$PARG" POWERAUDIT
  # Power Audit signs people in with App Service Authentication; let only the three Power Tax addresses through
  # (they check the shared key themselves).
  URL="https://management.azure.com/subscriptions/$(az account show --query id -o tsv)/resourceGroups/$PARG/providers/Microsoft.Web/sites/$PA/config/authsettingsV2?api-version=2022-03-01"
  TMP=$(mktemp)
  az rest --method get --url "$URL" -o json > "$TMP"
  python3 - "$TMP" <<'PY'
import json,sys
p=sys.argv[1];c=json.load(open(p));g=c.setdefault('properties',{}).setdefault('globalValidation',{})
want=['/api/integrations/power-tax/ping','/api/integrations/power-tax/clients','/api/integrations/power-tax/financials']
g['excludedPaths']=sorted(set((g.get('excludedPaths') or [])+want))
for k in ['id','name','type','location','systemData']: c.pop(k,None)
json.dump(c,open(p,'w'))
PY
  az rest --method put --url "$URL" --body @"$TMP" -o none && rm -f "$TMP"
  echo "Power Audit sign-in now lets Power Tax read /api/integrations/power-tax (shared key required)."
else echo "Power Audit web app not found (set POWERAUDIT_APP=<name>)."; fi
echo "Done. In Power Tax open a 1120, 1120-S, 1065 or 990 and click 'Import books'."
