---
name: rdp-monthly-allocation
description: Pulls hours per sprint broken down by client and person, then shows percentage per person per client. Queries Rawlings\Ground Breakers and Rawlings\Groundhog Day area paths. Sprints are 2 weeks. Exports to CSV on desktop.
type: reference
originSessionId: 0aff3b95-b552-4e7f-9e4e-2c76aaa9b556
---
## When This Skill Applies

- User asks for sprint hours, time breakdown, or hours by client/person
- User asks "show me hours this sprint", "how are hours distributed", or similar
- Area paths: `Rawlings\Ground Breakers` and `Rawlings\Groundhog Day`

## Step 1: Determine Sprint

Calculate the sprint iteration path. Sprints are 2-week cycles. The first sprint is `Rawlings\2026\2026-04-10`; each subsequent sprint starts 14 days later.

If the user specifies a sprint (e.g., "last sprint", "April 10", a date), use that. Otherwise default to the current sprint.

```powershell
$anchor = [datetime]'2026-04-10'   # first sprint start — DO NOT change this anchor
$today  = Get-Date
$sprintNum   = [Math]::Floor(($today - $anchor).Days / 14)
$sprintStart = $anchor.AddDays($sprintNum * 14)
$iterationPath = "Rawlings\$($sprintStart.Year)\$($sprintStart.ToString('yyyy-MM-dd'))"
```

For "last sprint", use `$anchor.AddDays(($sprintNum - 1) * 14)`.  
For a specific date the user provides, find the sprint that contains it: `$sprintNum = [Math]::Floor(([datetime]$userDate - $anchor).Days / 14)`.

## Step 2: Query ADO via PowerShell REST API

Use Windows integrated auth (`-UseDefaultCredentials`). Fetch all work items in both area paths for the sprint iteration that have hours recorded.

```powershell
$baseUrl = 'https://devops.ado.rawlingslou.prod/TFS2012'
$project = 'Rawlings'
$wiqlUrl = "$baseUrl/$project/_apis/wit/wiql?api-version=2.0"

$wiql = @"
SELECT [System.Id]
FROM WorkItems
WHERE (
    [System.AreaPath] UNDER 'Rawlings\Ground Breakers'
    OR [System.AreaPath] UNDER 'Rawlings\Groundhog Day'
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

Batch-fetch work items with the hours fields (up to 200 per request). Use the `?ids=` query param form — the `workItemsBatch` endpoint returns 404 on this ADO instance:

```powershell
$fields   = 'System.Id,System.Title,System.AssignedTo,System.AreaPath,Microsoft.VSTS.Scheduling.CompletedWork,Microsoft.VSTS.Scheduling.OriginalEstimate,Microsoft.VSTS.Scheduling.RemainingWork'
$allItems = @()
for ($i = 0; $i -lt $ids.Count; $i += 200) {
    $batch    = $ids[$i..([Math]::Min($i+199, $ids.Count-1))]
    $fetchUrl = "$baseUrl/_apis/wit/workitems?ids=$($batch -join ',')&fields=$fields&api-version=5.0"
    $allItems += (Invoke-RestMethod -Uri $fetchUrl -UseDefaultCredentials).value
}
```

## Step 3: Extract Client from Title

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

Use a single `Resolve-Client` function that applies title-content matches first, then canonical merges, then internal remapping:

```powershell
function Resolve-Client($title) {
    # Title-content matches — check before prefix extraction
    if ($title -match 'Oscar Pareo')                       { return 'Oscar Pareo' }
    if ($title -like 'BCBSARRx*')                          { return 'BCBSARRx' }
    if ($title -match 'Update Child Code in Mining Cache') { return 'BCBSARRx' }
    if ($title -like 'Performant Elevance*')               { return 'ElevanceMMMRx' }

    $client = Get-Client $title

    if ($client -eq 'SolutionsGroup' -or $client -eq 'Review documentation') { return 'ElevanceMMMRx' }

    # Merge variants into canonical names
    if ($client -like 'BCBS MN/Machinify*') { $client = 'BCBS MN/Machinify' }
    if ($client -like 'ElevanceMMMRx*')     { $client = 'ElevanceMMMRx' }
    if ($client -like 'Centene*')           { $client = 'Centene' }
    if ($client -like 'Arkansas Blue*')     { $client = 'Arkansas Blue' }
    if ($client -like 'CareFirstRx*')       { $client = 'CareFirstRx' }
    if ($client -like 'BCBSARRx*')          { $client = 'BCBSARRx' }
    if ($client -like 'ETL3 BCBSARRx*')     { $client = 'BCBSARRx' }

    # Remap internal/non-client prefixes to 'Internal'
    $internalPrefixes = @(
        'Unplanned Work','Training','Grace','James','Audra','Jamie','Tricia',
        'Claude','Anthropic','Canonical Mapping Testing','Test File','Data Study',
        'chimera','Field missing','Load Premera','Load WellCare','Load ',
        'LinkedIn','Linkedin','SP0410 Training','MAC Set Up','Mac Setup','QA1','TRGETLQA1',
        'Prep for Data Study','Update Goals','SP0424 Training','DA LinkedIn',
        'Industry knowledge','elt'
    )
    foreach ($p in $internalPrefixes) {
        if ($client -like "$p*" -or $title -like "$p*") { return 'Internal' }
    }
    return $client
}
```

**Known title patterns in this team:**

| Title prefix | Maps to client |
|---|---|
| `UnitedRx` | UnitedRx |
| `BCBSMNRx` | BCBSMNRx |
| `AetnaRCE` | AetnaRCE |
| `MMOHRx` | MMOHRx |
| `ElevanceMMMRx*` | ElevanceMMMRx (all variants merged) |
| `BCBS MN/Machinify*` | BCBS MN/Machinify (all variants merged) |
| `Centene*` | Centene (all variants merged) |
| `RDP` | Use second segment as client (e.g. "RDP - AetnaRCE - ..." → **AetnaRCE**) |
| `Arkansas Blue*` | Arkansas Blue (all variants merged) |
| `CareFirstRx*` | CareFirstRx (all variants merged) |
| title contains `Oscar Pareo` | Oscar Pareo (mid-title match) |
| `Prep for Data Study*`, `Update Goals*` | Internal |
| `LinkedIn*`, `Linkedin*`, `SP0410 Training`, `MAC Set Up`, `Mac Setup`, `QA1`, `TRGETLQA1*` | Internal |
| `Unplanned Work`, `Training`, person first names, `Claude`, `Anthropic`, etc. | Internal |
| No hyphen in title and >4 words | Internal/Other |

## Step 4: Calculate Hours

For each work item:
- **Primary hours**: `Microsoft.VSTS.Scheduling.CompletedWork`
- **Fallback**: If CompletedWork is 0 or absent but `OriginalEstimate` > 0, use OriginalEstimate and mark with `*`
- **Active items**: If both CompletedWork=0 and OriginalEstimate exists but RemainingWork < OriginalEstimate, hours worked = OriginalEstimate - RemainingWork

Only include items where hours > 0 after applying the above logic.

## Step 5: Group and Calculate Percentages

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

## Step 6: Display Results and Export CSV

Print a clearly formatted table. Include sprint label and both area paths in the header.

```
Sprint: 2026-04-10  (Ground Breakers + Groundhog Day)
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
# Add Susan Turchiano row — her time is spread equally across all clients in the report
$susanClients   = $summaryCsvRows | Where-Object { $_.Client -ne 'TOTAL' } | Select-Object -ExpandProperty Client | Sort-Object
$susanBase      = [Math]::Floor(100 / $susanClients.Count)
$susanRemainder = 100 - ($susanBase * $susanClients.Count)
for ($i = 0; $i -lt $susanClients.Count; $i++) {
    $pct = if ($i -lt $susanRemainder) { $susanBase + 1 } else { $susanBase }
    $output += [PSCustomObject]@{ Section='Detail'; Sprint=$sprintStart.ToString('yyyy-MM-dd'); Person='Susan Turchiano'; Client=$susanClients[$i]; Hours=0; PctOfPersonTotal="$pct%" }
}
$output += [PSCustomObject]@{ Section='Detail'; Sprint=$sprintStart.ToString('yyyy-MM-dd'); Person='Susan Turchiano'; Client='TOTAL'; Hours=0; PctOfPersonTotal='100%' }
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
# Add Susan Turchiano row — her time is spread equally across all clients in the report
$susanClients = $summaryOut | Where-Object { $_.Client -ne 'TOTAL' } | Select-Object -ExpandProperty Client | Sort-Object
$susanBase      = [Math]::Floor(100 / $susanClients.Count)
$susanRemainder = 100 - ($susanBase * $susanClients.Count)
for ($i = 0; $i -lt $susanClients.Count; $i++) {
    $pct = if ($i -lt $susanRemainder) { $susanBase + 1 } else { $susanBase }
    $output += [PSCustomObject]@{ Section='Detail'; Sprint='Combined'; Person='Susan Turchiano'; Client=$susanClients[$i]; Hours=0; PctOfPersonTotal="$pct%" }
}
$output += [PSCustomObject]@{ Section='Detail'; Sprint='Combined'; Person='Susan Turchiano'; Client='TOTAL'; Hours=0; PctOfPersonTotal='100%' }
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

**No items returned**: The iteration path doesn't exist. Query for available iterations:
```powershell
$itersUrl = "$baseUrl/$project/Rawlings%20Team/_apis/work/teamsettings/iterations?api-version=3.0"
Invoke-RestMethod -Uri $itersUrl -UseDefaultCredentials | Select-Object -ExpandProperty value | Select-Object name,path
```
Find the correct path for the target sprint and retry.

**Auth error (401/403)**: Confirm user is on corporate network or VPN. Windows NTLM auth requires domain connectivity.

**All hours are 0**: Tasks may not have had CompletedWork logged. Expand query to show OriginalEstimate as planned hours. Note this in output.

**Large result set (>200 IDs)**: Split `$ids` into batches of 200 and make multiple batch requests, then combine.
