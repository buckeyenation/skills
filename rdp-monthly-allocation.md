---
name: rdp-monthly-allocation
description: Pulls hours per sprint broken down by client and person, then shows percentage per person per client. Queries one or more ADO area paths. Sprints are 2 weeks. Exports to CSV on desktop.
type: reference
---
## When This Skill Applies

- User asks for sprint hours, time breakdown, or hours by client/person
- User asks "show me hours this sprint", "how are hours distributed", or similar

## Step 1: Collect Configuration

Ask the user for:
1. **ADO base URL** — e.g., `https://devops.yourorg.prod/TFS` or `https://dev.azure.com/yourorg`
2. **Project name** — the ADO project name (e.g., `MyProject`)
3. **Area paths** — one or more area paths to query (e.g., `YourOrg\TeamA` and `YourOrg\TeamB`)
4. **Sprint anchor date** — the start date of your first sprint (e.g., `2026-01-05`)
5. **Iteration path pattern** — how sprint iterations are named in ADO (e.g., `MyProject\2026\2026-01-05`)
6. **Manager name** — name to include as a manager row in the output (e.g., `Your Name`)

## Step 2: Determine Sprint

Calculate the sprint iteration path. Sprints are 2-week cycles anchored to the date provided in Step 1.

If the user specifies a sprint (e.g., "last sprint", "April 10", a date), use that. Otherwise default to the current sprint.

```powershell
$baseUrl   = 'REPLACE_WITH_ADO_BASE_URL'
$project   = 'REPLACE_WITH_PROJECT_NAME'
$areaPaths = @('REPLACE_AREA_PATH_1', 'REPLACE_AREA_PATH_2')   # add or remove as needed
$anchor    = [datetime]'REPLACE_SPRINT_ANCHOR_DATE'   # e.g. 2026-01-05
$iterPatternPrefix = 'REPLACE_ITERATION_PREFIX'   # e.g. MyProject\2026

$today  = Get-Date
$sprintNum   = [Math]::Floor(($today - $anchor).Days / 14)
$sprintStart = $anchor.AddDays($sprintNum * 14)
$iterationPath = "$iterPatternPrefix\$($sprintStart.ToString('yyyy-MM-dd'))"
```

For "last sprint", use `$anchor.AddDays(($sprintNum - 1) * 14)`.  
For a specific date the user provides, find the sprint that contains it: `$sprintNum = [Math]::Floor(([datetime]$userDate - $anchor).Days / 14)`.

## Step 3: Query ADO via PowerShell REST API

Use Windows integrated auth (`-UseDefaultCredentials`). Fetch all work items in all configured area paths for the sprint iteration that have hours recorded.

```powershell
$wiqlUrl = "$baseUrl/$project/_apis/wit/wiql?api-version=2.0"

# Build the area path filter dynamically from $areaPaths
$areaFilters = ($areaPaths | ForEach-Object { "[System.AreaPath] UNDER '$_'" }) -join "`n    OR "

$wiql = @"
SELECT [System.Id]
FROM WorkItems
WHERE (
    $areaFilters
)
AND [System.IterationPath] = '$iterationPath'
ORDER BY [System.AssignedTo]
"@

$body       = @{ query = $wiql } | ConvertTo-Json
$wiqlResult = Invoke-RestMethod -Uri $wiqlUrl -Method Post `
    -Body $body -ContentType 'application/json' -UseDefaultCredentials
$ids = $wiqlResult.workItems.id
```

If `$ids` is empty, the sprint path may be wrong. Query without the IterationPath filter to list available iteration paths, find the correct one, then retry.

Batch-fetch work items with the hours fields (up to 200 per request). Use the `?ids=` query param form — the `workItemsBatch` endpoint may not be supported on all ADO instances:

```powershell
$fields   = 'System.Id,System.Title,System.AssignedTo,System.AreaPath,Microsoft.VSTS.Scheduling.CompletedWork,Microsoft.VSTS.Scheduling.OriginalEstimate,Microsoft.VSTS.Scheduling.RemainingWork'
$allItems = @()
for ($i = 0; $i -lt $ids.Count; $i += 200) {
    $batch    = $ids[$i..([Math]::Min($i+199, $ids.Count-1))]
    $fetchUrl = "$baseUrl/_apis/wit/workitems?ids=$($batch -join ',')&fields=$fields&api-version=5.0"
    $allItems += (Invoke-RestMethod -Uri $fetchUrl -UseDefaultCredentials).value
}
```

## Step 4: Extract Client from Title

Any hyphen (` - `, `- `, ` -`, `-`) stops client extraction — only text before the first hyphen of any kind is the client candidate. If the candidate is more than 4 words it's treated as a task description, not a client.

```powershell
function Get-Client($title) {
    # RDP prefix: strip "RDP-" or "RDP - " and recurse on remainder
    if ($title -match '^RDP\s*-\s*(.+)') { return Get-Client $Matches[1].Trim() }
    # Client = everything before the first hyphen of any kind
    if ($title -match '^([^-]+)') {
        $c = $Matches[1].Trim()
        if ($c -and ($c -split '\s+' | Where-Object { $_ }).Count -le 4) { return $c }
    }
    return 'Internal/Other'
}
```

Use a single `Resolve-Client` function that applies title-content matches first, then canonical merges, then internal remapping. **Customize the client name variants and internal prefixes below for your organization's work item naming conventions.**

```powershell
function Resolve-Client($title) {
    $client = Get-Client $title

    # ── Merge title variants into canonical client names ──────────────
    # Add entries here for any client names that appear with multiple spellings or prefixes.
    # Example: if ($client -like 'AcmeHealth*') { $client = 'AcmeHealth' }

    # ── Remap internal/non-client prefixes to 'Internal' ─────────────
    # Add prefixes here that represent internal work, training, or non-client tasks.
    $internalPrefixes = @(
        'Unplanned Work', 'Training', 'Claude', 'Anthropic'
        # Add your team's internal task prefixes and team member first names here
    )
    foreach ($p in $internalPrefixes) {
        if ($client -like "$p*" -or $title -like "$p*") { return 'Internal' }
    }
    return $client
}
```

**How client names are extracted from work item titles:**

- Everything before the first hyphen is treated as the client name (e.g., `AcmeHealth - Story title` → `AcmeHealth`)
- Titles starting with `RDP - ` use the second segment (e.g., `RDP - AcmeHealth - ...` → `AcmeHealth`)
- If the candidate is more than 4 words or has no hyphen, it maps to `Internal/Other`

## Step 5: Calculate Hours

For each work item:
- **Primary hours**: `Microsoft.VSTS.Scheduling.CompletedWork`
- **Fallback**: If CompletedWork is 0 or absent but `OriginalEstimate` > 0, use OriginalEstimate and mark with `*`
- **Active items**: If both CompletedWork=0 and OriginalEstimate exists but RemainingWork < OriginalEstimate, hours worked = OriginalEstimate - RemainingWork

Only include items where hours > 0 after applying the above logic.

## Step 6: Group and Calculate Percentages

**Important:** PowerShell 5.1 does not support script blocks in `Measure-Object`. Always use explicit `foreach` loops to sum numeric values from arrays.

```powershell
# Group: person -> client -> total hours
$byPerson = $rows | Group-Object Person | Sort-Object Name

foreach ($pg in $byPerson) {
    $person      = $pg.Name
    $personTotal = 0.0
    foreach ($r in $pg.Group) { $personTotal += $r.Hours }

    $byClient = $pg.Group | Group-Object Client | Sort-Object Name
    foreach ($cg in $byClient) {
        $hrs = 0.0
        foreach ($r in $cg.Group) { $hrs += $r.Hours }
        $pct = [Math]::Round($hrs / $personTotal * 100, 0)
        # output row: $person, $cg.Name, $hrs, $pct
    }
}
```

## Step 7: Display Results and Export CSV

Print a clearly formatted table. Include sprint label and both area paths in the header.

```
Sprint: 2026-01-05  (TeamA + TeamB)
Hours shown: CompletedWork  (* = OriginalEstimate used as fallback)

Person              | Client        | Hours  | % of Person Total
--------------------|---------------|--------|------------------
Audra Campbell      | UnitedRx      |   8.0  |  40.0%
Audra Campbell      | Internal      |  12.0  |  60.0%
                    | TOTAL         |  20.0  |
James Drake         | UnitedRx      |  20.0  |  65.0%
James Drake         | BCBSMNRx      |  10.0  |  35.0%
                    | TOTAL         |  30.0  |
...

─────────────────────────────────────────────────────
Team Summary by Client:
Client        | Total Hours | % of All Team Hours
--------------|-------------|---------------------
UnitedRx      |    28.0     |  45.2%
BCBSMNRx      |    10.0     |  16.1%
Internal      |    12.0     |  19.4%
...
─────────────────────────────────────────────────────
Grand Total: XX.X hours
```

After displaying the table, export two sections to a single CSV on the desktop. Detail rows are sorted by Person then Sprint; team summary rows follow at the end sorted by Client.

```powershell
$basePath = "C:\Users\$env:USERNAME\Desktop\RDP_MonthlyAllocation_$($sprintStart.ToString('yyyy-MM-dd'))"
$csvPath  = "$basePath.csv"; $v = 2
while (Test-Path $csvPath) { $csvPath = "${basePath}_v$v.csv"; $v++ }

$detailCsvRows = @()
foreach ($row in $detailRows) {
    $detailCsvRows += [PSCustomObject]@{
        Section          = 'Detail'
        Sprint           = $sprintStart.ToString('yyyy-MM-dd')
        Person           = $row.Person
        Client           = $row.Client
        Hours            = $row.Hours
        PctOfPersonTotal = "$($row.Pct)%"
    }
}

$summaryCsvRows = @()
foreach ($row in $summaryRows) {
    $summaryCsvRows += [PSCustomObject]@{
        Section          = 'TeamSummary'
        Sprint           = $sprintStart.ToString('yyyy-MM-dd')
        Person           = ''
        Client           = $row.Client
        Hours            = $row.Hours
        PctOfPersonTotal = "$($row.PctOfAll)%"
    }
}

$grandTotal = 0.0
foreach ($r in $detailCsvRows) { $grandTotal += $r.Hours }

$blankRow = [PSCustomObject]@{ Section=''; Sprint=''; Person=''; Client=''; Hours=''; PctOfPersonTotal='' }
$output   = @()
foreach ($pg in ($detailCsvRows | Group-Object Person | Sort-Object Name)) {
    $personTotal = 0.0
    foreach ($r in $pg.Group) { $personTotal += $r.Hours }
    $personPct = [Math]::Round($personTotal / $grandTotal * 100, 1)

    $output += $pg.Group
    $output += [PSCustomObject]@{ Section='Detail'; Sprint=$sprintStart.ToString('yyyy-MM-dd'); Person=$pg.Name; Client='TOTAL'; Hours=$personTotal; PctOfPersonTotal='100%' }
    $output += $blankRow
}
# Add manager row — time is spread equally across all clients in the report
# Replace 'REPLACE_MANAGER_NAME' with the manager's display name from Step 1
$managerName    = 'REPLACE_MANAGER_NAME'
$mgrClients     = $summaryCsvRows | Where-Object { $_.Client -ne 'TOTAL' } | Select-Object -ExpandProperty Client | Sort-Object
$mgrBase        = [Math]::Floor(100 / $mgrClients.Count)
$mgrRemainder   = 100 - ($mgrBase * $mgrClients.Count)
for ($i = 0; $i -lt $mgrClients.Count; $i++) {
    $pct = if ($i -lt $mgrRemainder) { $mgrBase + 1 } else { $mgrBase }
    $output += [PSCustomObject]@{ Section='Detail'; Sprint=$sprintStart.ToString('yyyy-MM-dd'); Person=$managerName; Client=$mgrClients[$i]; Hours=0; PctOfPersonTotal="$pct%" }
}
$output += [PSCustomObject]@{ Section='Detail'; Sprint=$sprintStart.ToString('yyyy-MM-dd'); Person=$managerName; Client='TOTAL'; Hours=0; PctOfPersonTotal='100%' }
$output += $blankRow
$output += $summaryCsvRows
$output += [PSCustomObject]@{ Section='TeamSummary'; Sprint=$sprintStart.ToString('yyyy-MM-dd'); Person=''; Client='TOTAL'; Hours=$grandTotal; PctOfPersonTotal='100%' }

# Write to temp CSV, open in Excel to bold TOTAL rows, save as .xlsx
$xlsxPath = $csvPath -replace '\.csv$', '.xlsx'
$tempCsv  = "$env:TEMP\rdp_temp.csv"
$output | Export-Csv -Path $tempCsv -NoTypeInformation -Encoding UTF8

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false; $excel.DisplayAlerts = $false
try {
    $wb  = $excel.Workbooks.Open($tempCsv)
    $ws  = $wb.Worksheets.Item(1)
    $lastRow = $ws.UsedRange.Rows.Count
    $lastCol = $ws.UsedRange.Columns.Count
    for ($row = 2; $row -le $lastRow; $row++) {
        for ($col = 1; $col -le $lastCol; $col++) {
            if ($ws.Cells.Item($row, $col).Text -eq 'TOTAL') { $ws.Rows.Item($row).Font.Bold = $true; break }
        }
    }
    $wb.SaveAs($xlsxPath, 51)   # 51 = xlOpenXMLWorkbook
    $wb.Close($false)
} finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
Remove-Item $tempCsv -Force
Write-Host "Exported: $xlsxPath"
```

**When combining multiple sprints**, re-query each sprint, pool all raw rows together, then group by Person+Client and recalculate percentages from the combined totals. Set `Sprint = 'Combined'` in the output. Do NOT import the per-sprint CSV and try to sum from it — Hours values read back from CSV are strings and will silently produce zeros.

```powershell
# Pool raw rows from all sprints
$allRows = @($rowsSprint1) + @($rowsSprint2)   # each row: Person, Client, Hours (numeric)

# Combine by Person+Client
$detailOut = @()
foreach ($pg in ($allRows | Group-Object Person | Sort-Object Name)) {
    $personTotal = 0.0
    foreach ($r in $pg.Group) { $personTotal += $r.Hours }
    foreach ($cg in ($pg.Group | Group-Object Client | Sort-Object Name)) {
        $hrs = 0.0
        foreach ($r in $cg.Group) { $hrs += $r.Hours }
        $pct = [Math]::Round($hrs / $personTotal * 100, 0)
        $detailOut += [PSCustomObject]@{ Section='Detail'; Sprint='Combined'; Person=$pg.Name; Client=$cg.Name; Hours=$hrs; PctOfPersonTotal="$pct%" }
    }
}

# Team summary with grand total row
$grandTotal = 0.0
foreach ($r in $allRows) { $grandTotal += $r.Hours }
$summaryOut = @()
foreach ($cg in ($allRows | Group-Object Client | Sort-Object Name)) {
    $hrs = 0.0
    foreach ($r in $cg.Group) { $hrs += $r.Hours }
    $pct = [Math]::Round($hrs / $grandTotal * 100, 0)
    $summaryOut += [PSCustomObject]@{ Section='TeamSummary'; Sprint='Combined'; Person=''; Client=$cg.Name; Hours=$hrs; PctOfPersonTotal="$pct%" }
}
$summaryOut += [PSCustomObject]@{ Section='TeamSummary'; Sprint='Combined'; Person=''; Client='TOTAL'; Hours=$grandTotal; PctOfPersonTotal='100%' }

# Build output with per-person TOTAL rows, blank separators
$personGrandTotal = 0.0
foreach ($r in $detailOut) { $personGrandTotal += $r.Hours }

$blankRow = [PSCustomObject]@{ Section=''; Sprint=''; Person=''; Client=''; Hours=''; PctOfPersonTotal='' }
$output   = @()
foreach ($pg in ($detailOut | Group-Object Person | Sort-Object Name)) {
    $personTotal = 0.0
    foreach ($r in $pg.Group) { $personTotal += $r.Hours }
    $personPct = [Math]::Round($personTotal / $personGrandTotal * 100, 1)
    $output += $pg.Group
    $output += [PSCustomObject]@{ Section='Detail'; Sprint='Combined'; Person=$pg.Name; Client='TOTAL'; Hours=$personTotal; PctOfPersonTotal='100%' }
    $output += $blankRow
}
# Add manager row — time is spread equally across all clients in the report
# Replace 'REPLACE_MANAGER_NAME' with the manager's display name from Step 1
$mgrClients     = $summaryOut | Where-Object { $_.Client -ne 'TOTAL' } | Select-Object -ExpandProperty Client | Sort-Object
$mgrBase        = [Math]::Floor(100 / $mgrClients.Count)
$mgrRemainder   = 100 - ($mgrBase * $mgrClients.Count)
for ($i = 0; $i -lt $mgrClients.Count; $i++) {
    $pct = if ($i -lt $mgrRemainder) { $mgrBase + 1 } else { $mgrBase }
    $output += [PSCustomObject]@{ Section='Detail'; Sprint='Combined'; Person=$managerName; Client=$mgrClients[$i]; Hours=0; PctOfPersonTotal="$pct%" }
}
$output += [PSCustomObject]@{ Section='Detail'; Sprint='Combined'; Person=$managerName; Client='TOTAL'; Hours=0; PctOfPersonTotal='100%' }
$output += $blankRow
$output += $summaryOut

# Save as .xlsx with TOTAL rows bolded
$xlsxPath = $csvPath -replace '\.csv$', '.xlsx'
$tempCsv  = "$env:TEMP\rdp_temp.csv"
$output | Export-Csv -Path $tempCsv -NoTypeInformation -Encoding UTF8

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false; $excel.DisplayAlerts = $false
try {
    $wb  = $excel.Workbooks.Open($tempCsv)
    $ws  = $wb.Worksheets.Item(1)
    $lastRow = $ws.UsedRange.Rows.Count
    $lastCol = $ws.UsedRange.Columns.Count
    for ($row = 2; $row -le $lastRow; $row++) {
        for ($col = 1; $col -le $lastCol; $col++) {
            if ($ws.Cells.Item($row, $col).Text -eq 'TOTAL') { $ws.Rows.Item($row).Font.Bold = $true; break }
        }
    }
    $wb.SaveAs($xlsxPath, 51)
    $wb.Close($false)
} finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
Remove-Item $tempCsv -Force
Write-Host "Exported: $xlsxPath"
```

**Output is always saved as `.xlsx`** (not `.csv`) so bold formatting is preserved. If the file is locked, append `_v2`, `_v3`, etc. to the base name before the extension.

## Error Handling

**No items returned**: The iteration path doesn't exist. Query for available iterations (replace `YourTeam` with your ADO team name):
```powershell
$itersUrl = "$baseUrl/$project/YourTeam/_apis/work/teamsettings/iterations?api-version=3.0"
Invoke-RestMethod -Uri $itersUrl -UseDefaultCredentials | Select-Object -ExpandProperty value | Select-Object name,path
```
Find the correct path for the target sprint and retry.

**Auth error (401/403)**: Confirm user is on corporate network or VPN. Windows NTLM auth requires domain connectivity.

**All hours are 0**: Tasks may not have had CompletedWork logged. Expand query to show OriginalEstimate as planned hours. Note this in output.

**Large result set (>200 IDs)**: Split `$ids` into batches of 200 and make multiple batch requests, then combine.
