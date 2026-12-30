#!/usr/bin/env bash
#
# The extension installs and its pages render on the stack's CiviCRM, with
# no dependency on a dead API-key extension.
#
# Usage: bash tests/e2e/20-install.sh
set -uo pipefail
. "$(dirname "$0")/lib.sh"

echo "outlook365 e2e — installability"
echo

note "$(cv ev 'echo "CiviCRM " . CRM_Utils_System::version() . ", PHP " . PHP_VERSION . ", Smarty " . \Smarty\Smarty::SMARTY_VERSION;')"

cv api4 Extension.get '{"where":[["key","IN",["outlook365","keyring","authx"]]],"select":["key","status"],"checkPermissions":false}' \
  > "$OUT_DIR/extensions.json"
for ext in outlook365 keyring authx; do
  check "$ext is installed" \
    "$(python3 -c "
import json,sys
rows = json.load(open('$OUT_DIR/extensions.json'))
sys.exit(0 if any(r['key'] == '$ext' and r['status'] == 'installed' for r in rows) else 1)
" && echo 0 || echo 1)"
done

check "info.xml no longer requires com.cividesk.apikey" \
  "$(grep -q 'com.cividesk.apikey' "$(dirname "$0")/../../info.xml" && echo 1 || echo 0)"

# The permission the anonymous task pane needs; seed.php grants it.
subject="$(seed_subject)"
check "the existing contact lookup includes the linked display name" \
  "$(cv ev '
    $action = new \Civi\Api4\Action\Outlook\SaveContact("Outlook", "saveContact");
    $action->set("email", "outlook365-e2e@example.org");
    $result = new \Civi\Api4\Generic\Result();
    $action->_run($result);
    echo !empty($result[0]["contact_id.display_name"]) ? $result[0]["contact_id"] : 0;
  ' | grep -Fxq "$subject" && echo 0 || echo 1)"

for page in taskpane.html readtaskpane.html; do
  code="$(hit "page_$page" "$BASE_URL/civicrm/outlook365/$page")"
  check "civicrm/outlook365/$page renders" \
    "$([ "$code" = "200" ] && grep -q 'assets/civicrm.js' "$OUT_DIR/page_$page.body" && echo 0 || echo 1)" \
    "http=$code $(head -c 200 "$OUT_DIR/page_$page.body")"
  check "civicrm/outlook365/$page carries no unrendered Smarty" \
    "$(body_lacks "page_$page" '\{(ts|literal|crmScope|\$)' && echo 0 || echo 1)" \
    "$(grep -oE '\{(ts|literal|crmScope|\$)[^}]*\}' "$OUT_DIR/page_$page.body" 2>/dev/null | head -3)"
done

check "info.xml does not require dataprocessor" \
  "$(grep -q '<ext>dataprocessor</ext>' "$(dirname "$0")/../../info.xml" && echo 1 || echo 0)"

cv api4 KeyringProfile.get '{"where":[["name","=","Outlook 365"]],"select":["id","name","permissions"],"checkPermissions":false}' \
  > "$OUT_DIR/profile.json"
check "Keyring profile 'Outlook 365' is shipped with the required permissions" \
  "$(python3 -c "
import json, sys
rows = json.load(open('$OUT_DIR/profile.json'))
expected = {
  'access CiviCRM', 'access AJAX API', 'view all contacts',
  'edit all contacts', 'add contacts', 'view all activities', 'edit groups',
}
sys.exit(0 if len(rows) == 1 and set(rows[0].get('permissions') or []) == expected else 1)
" && echo 0 || echo 1)" \
  "$(cat "$OUT_DIR/profile.json")"

finish
