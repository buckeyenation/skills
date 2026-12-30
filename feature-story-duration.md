---
name: feature-story-duration
description: For a given Feature ID, finds child Stories with "test file review" in the title and calculates duration from ActivatedDate to ClosedDate for each. Exports results to CSV on desktop.
type: reference
---

## When This Skill Applies

- User asks about active/closed dates or duration for stories under a Feature
- User mentions "test file review" stories
- User wants to know how long test file review stories took

## Step 0: Ask for the Feature ID and ADO Connection Info

Before doing anything else, ask the user for:
1. **Feature ID** — the ADO Feature ID to analyze
2. **ADO base URL** — e.g., `https://devops.yourorg.prod/TFS` or `https://dev.azure.com/yourorg`
3. **Project name** — the ADO project name (e.g., `MyProject`)

Wait for their response, then use those values as `$featureId`, `$baseUrl`, `$project` throughout.

## Step 1: Fetch Child Stories of the Feature

Use the WIQL API to query for User Stories parented to the target feature with "test file review" in the title.

```powershell
$baseUrl    = 'REPLACE_WITH_ADO_BASE_URL'   # e.g. https://devops.yourorg.prod/TFS
$project    = 'REPLACE_WITH_PROJECT_NAME'
$featureId  = <ID provided by user>
$wiqlUrl    = "$baseUrl/$project/_apis/wit/wiql?api-version=2.0"

$wiql = @"
SELECT [System.Id]
FROM WorkItems
WHERE [System.WorkItemType] = 'User Story'
AND [System.Parent] = $featureId
AND [System.Title] CONTAINS 'test file review'
ORDER BY [System.Id]
"@

$body       = @{ query = $wiql } | ConvertTo-Json
$wiqlResult = Invoke-RestMethod -Uri $wiqlUrl -Method Post `
    -Body $body -ContentType 'application/json' -UseDefaultCredentials

$ids = $wiqlResult.workItems.id
```

**If $ids is empty** (WIQL `System.Parent` filter may not be supported on this ADO version), fall back to the relations API:

```powershell
# Fallback: get feature relations and extract child IDs
$featureUrl  = "$baseUrl/$project/_apis/wit/workitems/$featureId`?`$expand=relations&api-version=5.0"
$feature     = Invoke-RestMethod -Uri $featureUrl -UseDefaultCredentials
$childLinks  = $feature.relations | Where-Object { $_.rel -eq 'System.LinkTypes.Hierarchy-Forward' }
$ids         = $childLinks | ForEach-Object {
    [int]($_.url -split '/')[-1]
}
# After fetching the batch below, filter by WorkItemType and title
```

## Step 2: Batch-Fetch Story Details

Request the date fields along with title, state, and assigned-to.

```powershell
$fields = 'System.Id,System.Title,System.WorkItemType,System.State,System.AssignedTo,Microsoft.VSTS.Common.ActivatedDate,Microsoft.VSTS.Common.ClosedDate,System.CreatedDate'

# Process in batches of 200 using GET endpoint (POST batch endpoint 404s on this ADO instance)
$allItems = @()
for ($i = 0; $i -lt $ids.Count; $i += 200) {
    $batch    = $ids[$i..([Math]::Min($i + 199, $ids.Count - 1))]
    $idsParam = $batch -join ','
    $batchUrl = "$baseUrl/$project/_apis/wit/workitems?ids=$idsParam&fields=$fields&api-version=5.0"
    $allItems += (Invoke-RestMethod -Uri $batchUrl -UseDefaultCredentials).value
}

# If using the relations fallback, filter here:
$stories = $allItems | Where-Object {
    $_.fields.'System.WorkItemType' -eq 'User Story' -and
    (
        ($_.fields.'System.Title' -ilike '*test file*' -and $_.fields.'System.Title' -ilike '*review*') -or
        ($_.fields.'System.Title' -ilike '*file review*')
    ) -and
    $_.fields.'System.Title' -inotlike '*data study*'
}
# Otherwise (WIQL path already filtered — still apply data study exclusion):
$stories = $allItems | Where-Object {
    (
        ($_.fields.'System.Title' -ilike '*test file*' -and $_.fields.'System.Title' -ilike '*review*') -or
        ($_.fields.'System.Title' -ilike '*file review*')
    ) -and
    $_.fields.'System.Title' -inotlike '*data study*'
}
```

## Step 3: Calculate Duration

For each story:
- **ActivatedDate**: `Microsoft.VSTS.Common.ActivatedDate` — use `System.CreatedDate` as fallback if null
- **ClosedDate**: `Microsoft.VSTS.Common.ClosedDate` — if null, story is still open; use today's date and flag it
- **Duration**: calendar days from ActivatedDate to ClosedDate (or today if open)

```powershell
$today   = Get-Date
$results = foreach ($s in $stories) {
    $f            = $s.fields
    $title        = $f.'System.Title'
    $state        = $f.'System.State'
    $assignedTo   = $f.'System.AssignedTo'.displayName
    $activatedRaw = $f.'Microsoft.VSTS.Common.ActivatedDate'
    $closedRaw    = $f.'Microsoft.VSTS.Common.ClosedDate'

    # Determine activated date
    if ($activatedRaw) {
        $activated     = [datetime]$activatedRaw
        $activatedNote = ''
    } else {
        $activated     = [datetime]$f.'System.CreatedDate'
        $activatedNote = '(created date — no activated date logged)'
    }

    # Determine closed date and status
    if ($closedRaw) {
        $closed    = [datetime]$closedRaw
        $isOpen    = $false
        $statusNote = ''
    } else {
        $closed    = $today
        $isOpen    = $true
        $statusNote = 'OPEN — duration is days so far'
    }

    $durationDays = [int][Math]::Ceiling(($closed - $activated).TotalDays)

    # Category: Peer Review > Targeted Review > Test Files Review
    $category = if ($title -ilike '*peer review*') { 'Peer Review' }
                elseif ($title -ilike '*targeted*') { 'Targeted Review' }
                else                                { 'Test Files Review' }

    [PSCustomObject]@{
        Section       = 'Detail'
        Id            = $s.id
        Category      = $category
        Title         = $title
        AssignedTo    = $assignedTo
        State         = $state
        ActivatedDate = $activated.ToString('yyyy-MM-dd')
        ActivatedNote = $activatedNote
        ClosedDate    = if ($isOpen) { '(open)' } else { $closed.ToString('yyyy-MM-dd') }
        DurationDays  = $durationDays
        Status        = if ($isOpen) { $statusNote } else { 'Closed' }
    }
}
```

## Step 4: Display Results and Export CSV

Print results grouped by category in the console, then export detail rows followed by a blank separator row and summary rows to the desktop CSV.

```powershell
$categories = @('Test Files Review', 'Peer Review', 'Targeted Review')
foreach ($cat in $categories) {
    # @() forces array context — without it, a single-item result is a bare PSCustomObject
    # and .Count returns null, breaking the guard and the display count
    $group = @($results | Where-Object { $_.Category -eq $cat } | Sort-Object ActivatedDate)
    if ($group.Count -eq 0) { continue }
    Write-Host ""
    Write-Host "=== $cat ==="
    Write-Host ("{0,-8} {1,-55} {2,-12} {3,-12} {4}" -f 'ID','Title','Activated','Closed','Days')
    Write-Host ("-" * 100)
    foreach ($r in $group) {
        $t = if ($r.Title.Length -gt 54) { $r.Title.Substring(0,51) + '...' } else { $r.Title }
        Write-Host ("{0,-8} {1,-55} {2,-12} {3,-12} {4}" -f $r.Id, $t, $r.ActivatedDate, $r.ClosedDate, $r.DurationDays)
        if ($r.ActivatedNote) { Write-Host "         Note: $($r.ActivatedNote)" }
    }
    $avg = [int][Math]::Ceiling(($group | Measure-Object DurationDays -Average).Average)
    Write-Host "  Count: $($group.Count)   Avg: $avg days"
}

Write-Host ""
Write-Host "─── Overall ───"
$closed  = @($results | Where-Object { $_.Status -eq 'Closed' })
$open    = @($results | Where-Object { $_.Status -ne 'Closed' })
$avgAll  = if ($closed.Count -gt 0) {
    [int][Math]::Ceiling(($closed | Measure-Object DurationDays -Average).Average)
} else { 'N/A' }
Write-Host "Total: $($results.Count)   Closed: $($closed.Count)   Open: $($open.Count)   Avg duration (closed): $avgAll days"
Write-Host ""

# Build summary rows (one per category + overall)
# @() is critical: PS 5.1 Where-Object returns a bare object for single matches,
# making .Count null and causing the avg guard to fall through to 0
$summaryRows = @()
foreach ($cat in $categories) {
    $group = @($results | Where-Object { $_.Category -eq $cat })
    $avg   = if ($group.Count -gt 0) { [int][Math]::Ceiling(($group | Measure-Object DurationDays -Average).Average) } else { 0 }
    $summaryRows += [PSCustomObject]@{
        Section='Summary'; Id=''; Category=$cat; Title=''; AssignedTo=''; State=''
        ActivatedDate=''; ActivatedNote=''; ClosedDate=''; DurationDays=$avg
        Status="Count: $($group.Count)   Avg: $avg days"
    }
}
$summaryRows += [PSCustomObject]@{
    Section='Summary'; Id=''; Category='Overall'; Title=''; AssignedTo=''; State=''
    ActivatedDate=''; ActivatedNote=''; ClosedDate=''; DurationDays=$avgAll
    Status="Count: $($results.Count)   Avg: $avgAll days"
}

# Blank separator row
$blank = [PSCustomObject]@{ Section=''; Id=''; Category=''; Title=''; AssignedTo=''; State='';
                             ActivatedDate=''; ActivatedNote=''; ClosedDate=''; DurationDays=''; Status='' }

# Export: detail rows + blank + summary
$csvPath = "C:\Users\$env:USERNAME\Desktop\Feature_${featureId}_TestFileReview_Duration.csv"
$version = 1
while (Test-Path $csvPath) {
    $csvPath = "C:\Users\$env:USERNAME\Desktop\Feature_${featureId}_TestFileReview_Duration_v$version.csv"
    $version++
}
@($results | Sort-Object Category, ActivatedDate) + $blank + $summaryRows |
    Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8
Write-Host "Exported: $csvPath"
```

## Error Handling

**No stories returned from WIQL**: The `System.Parent` field may not be supported; use the relations API fallback in Step 1.

**Auth error (401/403)**: Must be on corporate network or VPN. Windows NTLM requires domain connectivity.

**ActivatedDate is null for all items**: Stories may have been created and moved directly to Closed without an Active state. Fall back to `System.CreatedDate` and note it in output.
