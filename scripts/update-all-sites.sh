#!/usr/bin/env bash
# Publish the current Power Tax version to the firm's own site and to every client site (resource groups tagged app=powertax).
# Usage (Azure Cloud Shell, from the powertax-azure folder):  bash scripts/update-all-sites.sh
set -uo pipefail
cd "$(dirname "$0")/.."
SITES="rg-powertax $(az group list --tag app=powertax --query "[].name" -o tsv | tr '\n' ' ')"
ok=0; failed=""
for RG in $(echo $SITES | tr ' ' '\n' | sort -u); do
  az group show -n "$RG" >/dev/null 2>&1 || continue
  echo "===== $RG ====="
  if RG="$RG" bash scripts/update.sh; then ok=$((ok+1)); else failed="$failed $RG"; fi
done
echo "Updated $ok site(s).${failed:+ Failed:$failed}"
