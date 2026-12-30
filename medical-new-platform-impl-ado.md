---
name: medical-new-platform-impl-ado
description: Creates ADO Features, Stories, and Tasks for a new platform implementation. Reads task data from a user-specified source file (Notion HTML export, Excel, CSV, etc.), auto-assigns stories to 6 fixed Features, shows proposed mapping for confirmation, then generates a PowerShell script to create all items in ADO.
user-invocable: true
allowed-tools:
  - Bash(python3 *)
  - Read
  - Write
---

# /medical-new-platform-impl-ado — New Platform Implementation ADO Items

Creates the 6 standard Features with their Stories in ADO for a new platform client implementation. Reads story titles from a source file, auto-assigns to features, confirms with user, then generates a PowerShell script to run on Windows.

Arguments: `$ARGUMENTS`

---

## The 6 Fixed Features

All features use this title format: `RDP - {Client} {Division} - New Platform Implementation - {Feature Name}`

1. Initial File / Layout Reviews
2. Mapping
3. Development
4. QA Review
5. Production
6. Implementation Closeout

---

## Step 1: Collect Parameters

Ask the user for all six values in a single message before proceeding:

1. **Data source** — file path to the downloaded source file (e.g., a Notion HTML export in Downloads, an Excel file, etc.)
2. **ADO base URL** — e.g., `https://devops.yourorg.prod/TFS` or `https://dev.azure.com/yourorg`
3. **Project name** — the ADO project name (e.g., `MyProject`)
4. **Area path** — the ADO area path (e.g., `YourOrg\YourTeam`)
5. **Client name** — replaces `{Client}` in Feature titles (e.g., `Cigna`)
6. **Division** — replaces `{Division}` in Feature titles (e.g., `Payment Integrity`)

Do not proceed until all six values are provided.

---

## Step 2: Read Data Source and Display Proposed Mapping

Run this Python on Mac to parse the data source, auto-assign stories to features, and display the proposed mapping for user confirmation.

Replace `SOURCE_FILE_PATH`, `REPLACE_CLIENT`, and `REPLACE_DIVISION` with the actual values provided by the user.

```python
from html.parser import HTMLParser
import os, re

SOURCE_FILE = 'SOURCE_FILE_PATH'
CLIENT      = 'REPLACE_CLIENT'
DIVISION    = 'REPLACE_DIVISION'

FEATURES = [
    'Initial File / Layout Reviews',
    'Mapping',
    'Development',
    'QA Review',
    'Production',
    'Implementation Closeout',
]

def assign_feature(name):
    n = name.lower()
    if any(k in n for k in ['approval', 'layout', 'file review', 'new db', 'data approval']):
        return 'Initial File / Layout Reviews'
    if n.strip() == 'mapping' or n.startswith('mapping ') or n.startswith('mapping\n'):
        return 'Mapping'
    if any(k in n for k in ['closeout', 'close out']):
        return 'Implementation Closeout'
    if any(k in n for k in ['promote dag', 'add dag to miva', 'miva pipeline',
                              'dev review / validation on the l-rps',
                              'final app dev', 'dmg review', 'snapshot database']):
        return 'Production'
    if (n.startswith('qa ') or n.startswith('qa/') or
        any(k in n for k in ['2nd category', 'full qa', 'data validation',
                              'qa compares', 'qa decides',
                              'qa/dev', 'qa review', 'qa spreadsheet', 'qa test'])):
        return 'QA Review'
    return 'Development'

# ── Parse HTML (Notion export) ────────────────────────────────────────
class TableExtractor(HTMLParser):
    def __init__(self):
        super().__init__()
        self.rows, self.current_row, self.current_cell = [], [], ''
        self.in_cell = self.skip = False
    def handle_starttag(self, tag, attrs):
        if tag in ['style','script']: self.skip = True
        if tag == 'tr': self.current_row = []
        if tag in ['td','th']: self.in_cell = True; self.current_cell = ''
        if tag == 'br' and self.in_cell: self.current_cell += ' '
    def handle_endtag(self, tag):
        if tag in ['style','script']: self.skip = False
        if tag in ['td','th']: self.current_row.append(self.current_cell.strip()); self.in_cell = False
        if tag == 'tr' and self.current_row: self.rows.append(self.current_row)
    def handle_data(self, data):
        if not self.skip and self.in_cell: self.current_cell += data

ext = os.path.splitext(SOURCE_FILE)[1].lower()
stories = []

if ext in ['.html', '.htm']:
    with open(SOURCE_FILE, encoding='utf-8') as f:
        html = f.read()
    p = TableExtractor()
    p.feed(html)
    for row in p.rows[1:]:
        if len(row) >= 2 and row[0].strip().isdigit():
            stories.append({'num': int(row[0].strip()), 'title': row[1].strip()})

elif ext in ['.xlsx', '.xls']:
    import openpyxl
    wb = openpyxl.load_workbook(SOURCE_FILE, data_only=True)
    ws = wb.worksheets[0]
    for row in ws.iter_rows(min_row=2, values_only=True):
        num = str(row[0]).strip() if row[0] else ''
        title = str(row[1]).strip() if row[1] else ''
        if num.isdigit() and title and title != 'None':
            stories.append({'num': int(num), 'title': title})

elif ext == '.csv':
    import csv
    with open(SOURCE_FILE, encoding='utf-8') as f:
        reader = csv.reader(f)
        next(reader)
        for row in reader:
            if len(row) >= 2 and row[0].strip().isdigit():
                stories.append({'num': int(row[0].strip()), 'title': row[1].strip()})

# ── Auto-assign ───────────────────────────────────────────────────────
mapping = {f: [] for f in FEATURES}
for s in stories:
    mapping[assign_feature(s['title'])].append(s)

# ── Display proposed mapping ──────────────────────────────────────────
print(f'\nProposed Feature Mapping — {CLIENT} {DIVISION}')
print('=' * 72)
for feat in FEATURES:
    ft = f'RDP - {CLIENT} {DIVISION} - New Platform Implementation - {feat}'
    items = mapping[feat]
    print(f'\n[{feat}]  ({len(items)} stories)')
    print(f'  ADO Title: {ft}')
    if items:
        for s in items:
            print(f'  {s["num"]:>3}. {s["title"][:80]}')
    else:
        print('  (no stories assigned)')
print('\n' + '=' * 72)
print('Confirm this mapping or specify adjustments before proceeding.')
```

After displaying the mapping, ask the user to confirm or request changes. Do not proceed to Step 3 until the user confirms.

---

## Step 3: Generate PowerShell Script

Once the user confirms the mapping, run this Python to generate the PowerShell script with all data embedded. Re-run the parse + assign block from Step 2 first (in the same Python session or prepend it), then continue:

```python
import json, os

def sanitize(text):
    """Normalize Unicode punctuation that breaks PowerShell string literals."""
    return (text
        .replace('“', '"').replace('”', '"')
        .replace('‘', "'").replace('’', "'")
        .replace('–', '-').replace('—', '-')
        .replace(' ', ' ').replace('•', '-'))

area_path = 'REPLACE_AREA_PATH'
client    = 'REPLACE_CLIENT'
division  = 'REPLACE_DIVISION'
base_url  = 'REPLACE_WITH_ADO_BASE_URL'   # e.g. https://devops.yourorg.prod/TFS
project   = 'REPLACE_WITH_PROJECT_NAME'

# Build features list with stories
features_data = []
for feat_name in FEATURES:
    title = f'RDP - {client} {division} - New Platform Implementation - {feat_name}'
    story_list = [s['title'] for s in mapping[feat_name]]
    features_data.append({'title': title, 'stories': story_list})

# ── Emit PowerShell ───────────────────────────────────────────────────
lines = []
lines.append(f'$areaPath = {json.dumps(area_path)}')
lines.append(f'$baseUrl  = {json.dumps(base_url)}')
lines.append(f'$project  = {json.dumps(project)}')
lines.append('')
lines.append('function New-AdoWorkItem { param([string]$Type,[object[]]$Ops)')
lines.append('  $url=$baseUrl+\'/\'+$project+\'/_apis/wit/workitems/$\'+($Type -replace \' \',\'%20\')+\'?api-version=5.0\'')
lines.append('  $body=ConvertTo-Json -InputObject @($Ops) -Depth 6')
lines.append('  try { return Invoke-RestMethod -Uri $url -Method Post -Body $body -ContentType \'application/json-patch+json\' -UseDefaultCredentials }')
lines.append('  catch { Write-Host "  ERROR: $_"; return $null } }')
lines.append('')
lines.append('$createdF=0; $createdS=0; $errors=[System.Collections.Generic.List[string]]::new()')
lines.append('$createdFeatureIds=[System.Collections.Generic.List[int]]::new()')
lines.append('')

for feat in features_data:
    ft = sanitize(feat['title']).replace("'", "''")
    lines.append(f"# ── Feature: {feat['title'][:60]} ──")
    lines.append(f'$fResult = New-AdoWorkItem -Type \'Feature\' -Ops @(')
    lines.append(f"  @{{op=\'add\';path=\'/fields/System.Title\';value=\'{ft}\'}}")
    lines.append(f"  @{{op=\'add\';path=\'/fields/System.AreaPath\';value=$areaPath}}")
    lines.append(f')')
    lines.append(f'if ($fResult) {{ $createdF++; $createdFeatureIds.Add($fResult.id); Write-Host "Feature $($fResult.id): {feat["title"][:50]}" }}')
    lines.append(f'else {{ $errors.Add("FAILED Feature: {feat["title"][:50]}") }}')
    if feat['stories']:
        lines.append(f'if ($fResult) {{')
        for story in feat['stories']:
            st = sanitize(story).replace("'", "''").replace('\n', ' ')[:200]
            lines.append(f"  $sResult = New-AdoWorkItem -Type 'User Story' -Ops @(")
            lines.append(f"    @{{op='add';path='/fields/System.Title';value='{st}'}}")
            lines.append(f"    @{{op='add';path='/fields/System.AreaPath';value=$areaPath}}")
            lines.append(f"    @{{op='add';path='/relations/-';value=@{{rel='System.LinkTypes.Hierarchy-Reverse';url=$fResult.url;attributes=@{{}}}}}}")
            lines.append(f"  )")
            lines.append(f"  if ($sResult) {{ $createdS++ }} else {{ $errors.Add('  FAILED Story: {st[:60]}') }}")
        lines.append(f'}}')
    lines.append('')

lines.append('Write-Host ""')
lines.append('Write-Host ("=" * 60)')
lines.append('Write-Host "Complete.  Features: $createdF  Stories: $createdS"')
lines.append('if ($errors.Count -gt 0) { $errors | ForEach-Object { Write-Host $_ } }')
lines.append('Write-Host "Created Feature IDs: $($createdFeatureIds -join \', \')"')
lines.append('Write-Host ("=" * 60)')

script = '\n'.join(lines)
out_path = os.path.expanduser('~/Downloads/ado_platform_impl.ps1')
with open(out_path, 'w') as f:
    f.write(script)
print(f'Script saved to: {out_path}')
print(f'Features: {len(features_data)}  Stories: {sum(len(f["stories"]) for f in features_data)}')
```

---

## Step 4: User Runs Script on Windows

Tell the user:
> The PowerShell script has been saved to `~/Downloads/ado_platform_impl.ps1`. Copy it to your Windows machine (ensure you are connected to your corporate network or VPN) and run:
> ```powershell
> powershell -ExecutionPolicy Bypass -File "C:\Users\%USERNAME%\Desktop\ado_platform_impl.ps1"
> ```
> Paste the output back here when done.

---

## Error Handling

**Auth error (401/403):** Must run from a Windows machine connected to your corporate network or VPN. Windows NTLM auth requires domain connectivity.
**Work item type not found:** Query available types: `(Invoke-RestMethod -Uri ($baseUrl+'/'+$project+'/_apis/wit/workitemtypes?api-version=5.0') -UseDefaultCredentials).value.name`
**HTML file not found:** Confirm the Notion export was fully downloaded and unzipped. The HTML file may be inside a nested zip.
