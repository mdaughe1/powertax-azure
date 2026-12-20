#!/usr/bin/env bash
# Connect Power Tax to Power Books and Power Audit (books for business and nonprofit returns), Power Sales (sales orders
# with budgeted hours, firm site only) and Power Time (time recorded on engagements). Client sites: RG=rg-pt-<name>.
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
# ---- Power Sales: sales orders (budgeted hours and fee) for the firm's own site only ----
if [ "$RG" = "rg-powertax" ] && [ -z "${SKIP_SALES:-}" ]; then
  PS="${POWERSALES_APP:-$(az webapp list --query "[?contains(name,'salesdesk')]|[0].name" -o tsv)}"
  if [ -n "$PS" ]; then
    PSRG="${POWERSALES_RG:-$(az webapp list --query "[?name=='$PS']|[0].resourceGroup" -o tsv)}"
    connect "Power Sales" "$PS" "$PSRG" POWERSALES
    URL="https://management.azure.com/subscriptions/$(az account show --query id -o tsv)/resourceGroups/$PSRG/providers/Microsoft.Web/sites/$PS/config/authsettingsV2?api-version=2022-03-01"
    TMP=$(mktemp); az rest --method get --url "$URL" -o json > "$TMP"
    python3 - "$TMP" <<'PY'
import json,sys
p=sys.argv[1];c=json.load(open(p));g=c.setdefault('properties',{}).setdefault('globalValidation',{})
g['excludedPaths']=sorted(set((g.get('excludedPaths') or [])+['/api/integrations/power-tax/orders']))
for k in ['id','name','type','location','systemData']: c.pop(k,None)
json.dump(c,open(p,'w'))
PY
    az rest --method put --url "$URL" --body @"$TMP" -o none && rm -f "$TMP"
    echo "Power Sales sign-in now lets Power Tax read /api/integrations/power-tax/orders (shared key required)."
  else echo "Power Sales web app not found (set POWERSALES_APP=<name>)."; fi
fi
# ---- Power Time (Power Firm client apps): time recorded on tax engagements ----
PT_APP="${POWERTIME_APP:-$(az webapp list --query "[?name=='mldc-power-apps']|[0].name" -o tsv)}"
if [ -n "$PT_APP" ]; then
  PTRG="${POWERTIME_RG:-$(az webapp list --query "[?name=='$PT_APP']|[0].resourceGroup" -o tsv)}"
  ACCT=$(az functionapp config appsettings list -n "$FUNC" -g "$RG" --query "[?name=='PORTAL_ACCOUNT'].value | [0]" -o tsv)
  [ -n "$ACCT" ] || ACCT="${POWERTIME_ACCOUNT:-}"
  [ -n "$ACCT" ] || read -rp "Your firm's Power Firm account code (for Power Time; leave empty to skip): " ACCT
  if [ -n "$ACCT" ]; then
    # one key for all Power Tax sites: reuse the one Power Time already has, or make it
    TKEY=$(az webapp config appsettings list -n "$PT_APP" -g "$PTRG" --query "[?name=='POWER_TAX_TIME_KEY'].value | [0]" -o tsv)
    if [ -z "$TKEY" ]; then TKEY=$(openssl rand -hex 24); az webapp config appsettings set -n "$PT_APP" -g "$PTRG" --settings POWER_TAX_TIME_KEY="$TKEY" -o none; fi
    PTHOST=$(az webapp show -n "$PT_APP" -g "$PTRG" --query defaultHostName -o tsv)
    az functionapp config appsettings set -n "$FUNC" -g "$RG" -o none --settings POWERTIME_URL="https://$PTHOST" POWERTIME_KEY="$TKEY" POWERTIME_ACCOUNT="$ACCT"
    unset TKEY; echo "Connected Power Time ($PTHOST, account $ACCT) to Power Tax."
  fi
else echo "Power Time (mldc-power-apps) not found (set POWERTIME_APP=<name>)."; fi
echo "Done. In Power Tax open a 1120, 1120-S, 1065 or 990 and click 'Import books'; on any return use ⏱ Time to attach a sales order and record time."
