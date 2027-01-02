#!/usr/bin/env python3
# Builds Code_single.gs from the canonical v15 backend and app-page.html.
# Run from any working directory: python web-src/build-appsscript.py
from pathlib import Path
import base64
import re

ROOT = Path(__file__).resolve().parents[1]
CODE_PATH = ROOT / "apps-script" / "Code.gs"
PAGE_PATH = ROOT / "web-src" / "app-page.html"
OUTPUT_PATH = ROOT / "apps-script" / "Code_single.gs"

code = CODE_PATH.read_text(encoding="utf-8")
page = PAGE_PATH.read_text(encoding="utf-8")

if 'name="app-version" content="v15' not in page:
    raise SystemExit("Refusing to build Code_single.gs: app-page.html is not v15.")

# The split project serves Index.html; the single-file project embeds the
# canonical v15 page and injects its own Apps Script deployment URL.
code, removed = re.subn(
    r"function doGet\(\)\s*\{.*?\n\}\n",
    "",
    code,
    count=1,
    flags=re.S,
)
if removed != 1:
    raise SystemExit("Could not safely remove exactly one doGet() from Code.gs.")

code = "\n".join(
    line for line in code.splitlines() if "@split-only" not in line
).rstrip()

encoded = base64.b64encode(page.encode("utf-8")).decode("ascii")
chunks = [encoded[i:i + 120] for i in range(0, len(encoded), 120)]

head = r"""// مخازن بنبان: الربط بين البرنامج والشيت
// ملف واحد جاهز: لا تستخدميه مع Code.gs (استخدمي واحد بس)
var BB_SINGLE_ = true;
function doGet() {
  guardBundle_();
  var html = Utilities.newBlob(Utilities.base64Decode(PAGE_B64_.join(''))).getDataAsString('UTF-8');
  var endpoint = ScriptApp.getService().getUrl() || '';
  var configure = '<script>window.WP_API_ENDPOINT=' + JSON.stringify(endpoint) + ';try{localStorage.setItem(\'wp-webapp-url\',' + JSON.stringify(endpoint) + ')}catch(e){}</script>';
  html = html.replace('</head>', configure + '</head>');
  return HtmlService.createHtmlOutput(html)
    .setTitle('Warehouse Pro')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
"""

output = (
    head
    + code
    + "\n\n// ===== الواجهة (app-page.html) مدمجة هنا – لا تعدّلي هذا الجزء =====\n"
    + "var PAGE_B64_ = [\n"
    + ",\n".join("'" + chunk + "'" for chunk in chunks)
    + "\n];\n"
)

OUTPUT_PATH.write_text(output, encoding="utf-8")
print(f"Built {OUTPUT_PATH.relative_to(ROOT)} from Code.gs + web-src/app-page.html")
