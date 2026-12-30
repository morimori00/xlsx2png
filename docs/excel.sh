#!/usr/bin/env bash
# Excel's own picture of a workbook, to compare with ours, without a computer that has Excel:
#   EXCEL_TENANT=... EXCEL_DRIVE=... docs/excel.sh book.xlsx out     -> out.pdf, out-1.png, out-2.png, ...
# Microsoft 365 converts the file to PDF (Microsoft Graph, at most 2 MB). It prints: a sheet that should be one picture needs
# "fit to 1 page" in its page setup, and gridlines only show if they are printed. A reference for the eye, not for pixels.
# EXCEL_TENANT: tenant id. EXCEL_DRIVE: id of a drive used for nothing else; the file is there only during the conversion.
# The client id and secret of the app go in as basic authentication, added by the network secret of the cloud environment for
# login.microsoftonline.com. They are never in this repository.
set -euo pipefail
[ $# = 2 ] || { sed -n '2,4p' "$0"; exit 2; }
: "${EXCEL_TENANT:?}" "${EXCEL_DRIVE:?}"
graph="https://graph.microsoft.com/v1.0/drives/$EXCEL_DRIVE"

token=$(curl -sS "https://login.microsoftonline.com/$EXCEL_TENANT/oauth2/v2.0/token" \
  -d grant_type=client_credentials --data-urlencode scope=https://graph.microsoft.com/.default |
  jq -er '.access_token // ((.error_description // "no token") + "\n" | halt_error)')
call() { curl -sS --fail-with-body -H @<(echo "Authorization: Bearer $token") "$@"; }

id=$(call -T "$1" -H 'Content-Type: application/octet-stream' "$graph/root:/xlsx2png-$(date +%s)-$RANDOM.xlsx:/content" | jq -er .id)
trap 'call -X DELETE "$graph/items/$id"' EXIT
call -L -o "$2.pdf" "$graph/items/$id/content?format=pdf"
pdftoppm -r 96 -png "$2.pdf" "$2"
ls "$2".pdf "$2"-*.png
