---
name: medical-implementation-ado-template
description: Reads the RDP Implementation Template Excel file and creates Features, User Stories, and Tasks in ADO under a specified area path. Prompts for Area Path, Client, Division, and Set # before creating items.
type: reference
---

## When This Skill Applies

- User asks to create work items from the RDP implementation template
- User says "create the RDP items", "spin up the ADO items for a new client", or similar
- User wants to populate an ADO area path with a new client's RDP implementation plan

---

## Step 1: Collect Parameters from User

Before running any code, ask the user for all seven values in a single message:

1. **ADO base URL** — e.g., `https://devops.yourorg.prod/TFS` or `https://dev.azure.com/yourorg`
2. **Project name** — the ADO project name (e.g., `MyProject`)
3. **Area path** — the ADO area path where all work items will be created (e.g., `YourOrg\YourTeam`)
4. **Client name** — replaces `{Client}` in all work item titles (e.g., `AetnaRCE`)
5. **Division** — replaces `{Division}` in Feature titles only (e.g., `Pharmacy`)
6. **Set number** — replaces `Set #` in Story titles (e.g., `1`)
7. **Template Excel file path** — full path to the RDP Implementation Template Excel file (e.g., `C:\Users\you\Documents\RDP - Implementation Template.xlsx`)

Do not proceed until the user provides all values.

Do not proceed until the user provides all of Area path, Client, Division, and Set number.

---

## Step 2: Read Excel and Display Feature List

Use the parameters from Step 1. Run the following PowerShell to read the template and display the feature menu.

```powershell
# ── Parameters from user ──────────────────────────────────────────────
$areaPath = 'REPLACE_WITH_AREA_PATH' # e.g. YourOrg\YourTeam
$client   = 'REPLACE_WITH_CLIENT'    # e.g. AetnaRCE
$division = 'REPLACE_WITH_DIVISION'  # e.g. Pharmacy
$setNum   = 'REPLACE_WITH_SET'       # e.g. 1

$xlPath = 'REPLACE_WITH_TEMPLATE_PATH'   # full path to your RDP Implementation Template Excel file

$excel = New-Object -ComObject Excel.Application
$excel.Visible       = $false
$excel.DisplayAlerts = $false

try {
    $wb      = $excel.Workbooks.Open($xlPath)
    $ws      = $wb.Worksheets.Item(1)
    $lastRow = $ws.UsedRange.Rows.Count

    $script:features = [System.Collections.Generic.List[hashtable]]::new()
    $curFeature = $null
    $curStory   = $null

    for ($row = 2; $row -le $lastRow; $row++) {
        $fTitle = $ws.Cells.Item($row,  2).Text.Trim()
        $fDesc  = $ws.Cells.Item($row,  3).Text.Trim()
        $sTitle = $ws.Cells.Item($row,  4).Text.Trim()
        $sPts   = $ws.Cells.Item($row,  5).Text.Trim()
        $sDesc  = $ws.Cells.Item($row,  6).Text.Trim()
        $sAC    = $ws.Cells.Item($row,  7).Text.Trim()
        $tTitle = $ws.Cells.Item($row,  8).Text.Trim()
        $tDesc  = $ws.Cells.Item($row,  9).Text.Trim()
        $tEst   = $ws.Cells.Item($row, 10).Text.Trim()
        $tOwner = $ws.Cells.Item($row, 11).Text.Trim()

        if ($fTitle) {
            $ft = $fTitle -replace '\{Client\}', $client -replace '\{Division\}', $division
            $curFeature = @{ Title=$ft; Description=$fDesc; Stories=[System.Collections.Generic.List[hashtable]]::new() }
            $script:features.Add($curFeature)
            $curStory = $null
        } elseif ($sTitle -and $curFeature) {
            if ($sTitle -imatch 'rx.*(impl|only|specific)|pharmacy.*only') { $curStory = $null; continue }
            $st  = $sTitle -replace '\{Client\}', $client -replace 'Set #', "Set $setNum"
            $pts = if ($sPts -match '^\d') { [double]$sPts } else { $null }
            $curStory = @{ Title=$st; Points=$pts; Description=$sDesc; AcceptanceCriteria=$sAC; Tasks=[System.Collections.Generic.List[hashtable]]::new() }
            $curFeature.Stories.Add($curStory)
        } elseif ($tTitle -and $curStory) {
            if ($tTitle -imatch 'rx.*(impl|only|specific)|pharmacy.*only') { continue }
            $act = switch ($tOwner.ToUpper().Trim()) { 'DA'{'Requirements'} 'DEV'{'Development'} 'MGR'{'Documentation'} default{''} }
            $tt  = $tTitle -replace '\{Client\}', $client
            $est = if ($tEst -match '^\d') { [double]$tEst } else { $null }
            $curStory.Tasks.Add(@{ Title=$tt; Description=$tDesc; Estimate=$est; Activity=$act })
        }
    }
} finally {
    $wb.Close($false)
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}

# ── Display feature menu ──────────────────────────────────────────────
Write-Host ""
Write-Host "Medical Implementation ADO Template — Features"
Write-Host ("─" * 72)
for ($i = 0; $i -lt $script:features.Count; $i++) {
    $f          = $script:features[$i]
    $storyCount = $f.Stories.Count
    $taskCount  = ($f.Stories | ForEach-Object { $_.Tasks.Count } | Measure-Object -Sum).Sum
    Write-Host ("[{0}] {1}" -f ($i + 1), $f.Title)
    Write-Host ("     {0} stories  |  {1} tasks" -f $storyCount, $taskCount)
}
Write-Host ("─" * 72)
Write-Host "Reply with 'all' to create everything, or enter feature numbers separated by commas (e.g. 1,3)."
```

After running this block, ask the user which features to create.

---

## Step 3: Create Work Items in ADO

Once the user provides their selection, determine `$selectedFeatures` from `$script:features` using the chosen indices (1-based), then run the full block below. Re-declare all parameters and re-read the Excel at the top since PowerShell state does not persist between runs.

```powershell
# ── Parameters (re-declare from Step 1 values) ───────────────────────
$areaPath = 'REPLACE_WITH_AREA_PATH'
$client   = 'REPLACE_WITH_CLIENT'
$division = 'REPLACE_WITH_DIVISION'
$setNum   = 'REPLACE_WITH_SET'
$baseUrl  = 'REPLACE_WITH_ADO_BASE_URL'   # e.g. https://devops.yourorg.prod/TFS
$project  = 'REPLACE_WITH_PROJECT_NAME'

# ── Sanitize Unicode characters that cause ADO API failures ──────────
function Sanitize-Text {
    param([string]$t)
    if (-not $t) { return $t }
    $t = $t -replace [char]0x201C, '"'   # left double quote
    $t = $t -replace [char]0x201D, '"'   # right double quote
    $t = $t -replace [char]0x2018, "'"   # left single quote
    $t = $t -replace [char]0x2019, "'"   # right single quote
    $t = $t -replace [char]0x2013, '-'   # en-dash
    $t = $t -replace [char]0x2014, '-'   # em-dash
    $t = $t -replace [char]0x00A0, ' '   # non-breaking space
    $t = $t -replace [char]0x2022, '-'   # bullet point
    return $t
}

# ── Re-read Excel ─────────────────────────────────────────────────────
$xlPath = 'REPLACE_WITH_TEMPLATE_PATH'   # full path to your RDP Implementation Template Excel file
$excel  = New-Object -ComObject Excel.Application
$excel.Visible = $false; $excel.DisplayAlerts = $false

try {
    $wb      = $excel.Workbooks.Open($xlPath)
    $ws      = $wb.Worksheets.Item(1)
    $lastRow = $ws.UsedRange.Rows.Count
    $allFeatures = [System.Collections.Generic.List[hashtable]]::new()
    $curFeature = $null; $curStory = $null

    for ($row = 2; $row -le $lastRow; $row++) {
        $fTitle = $ws.Cells.Item($row,  2).Text.Trim()
        $fDesc  = $ws.Cells.Item($row,  3).Text.Trim()
        $sTitle = $ws.Cells.Item($row,  4).Text.Trim()
        $sPts   = $ws.Cells.Item($row,  5).Text.Trim()
        $sDesc  = $ws.Cells.Item($row,  6).Text.Trim()
        $sAC    = $ws.Cells.Item($row,  7).Text.Trim()
        $tTitle = $ws.Cells.Item($row,  8).Text.Trim()
        $tDesc  = $ws.Cells.Item($row,  9).Text.Trim()
        $tEst   = $ws.Cells.Item($row, 10).Text.Trim()
        $tOwner = $ws.Cells.Item($row, 11).Text.Trim()

        if ($fTitle) {
            $ft = Sanitize-Text ($fTitle -replace '\{Client\}', $client -replace '\{Division\}', $division)
            $curFeature = @{ Title=$ft; Description=(Sanitize-Text $fDesc); Stories=[System.Collections.Generic.List[hashtable]]::new() }
            $allFeatures.Add($curFeature); $curStory = $null
        } elseif ($sTitle -and $curFeature) {
            if ($sTitle -imatch 'rx.*(impl|only|specific)|pharmacy.*only') { $curStory = $null; continue }
            $st  = Sanitize-Text ($sTitle -replace '\{Client\}', $client -replace 'Set #', "Set $setNum")
            $pts = if ($sPts -match '^\d') { [double]$sPts } else { $null }
            $curStory = @{ Title=$st; Points=$pts; Description=(Sanitize-Text $sDesc); AcceptanceCriteria=(Sanitize-Text $sAC); Tasks=[System.Collections.Generic.List[hashtable]]::new() }
            $curFeature.Stories.Add($curStory)
        } elseif ($tTitle -and $curStory) {
            if ($tTitle -imatch 'rx.*(impl|only|specific)|pharmacy.*only') { continue }
            $act = switch ($tOwner.ToUpper().Trim()) { 'DA'{'Requirements'} 'DEV'{'Development'} 'MGR'{'Documentation'} default{''} }
            $tt  = Sanitize-Text ($tTitle -replace '\{Client\}', $client)
            $est = if ($tEst -match '^\d') { [double]$tEst } else { $null }
            $curStory.Tasks.Add(@{ Title=$tt; Description=(Sanitize-Text $tDesc); Estimate=$est; Activity=$act })
        }
    }
} finally {
    $wb.Close($false); $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}

# ── Filter to selected features (set $selectedIndices before running) ─
# For all: $selectedIndices = 1..$allFeatures.Count
# For specific: $selectedIndices = @(1,3,5)
$selectedFeatures = $selectedIndices | ForEach-Object { $allFeatures[$_ - 1] }

# ── Helper: create one work item ─────────────────────────────────────
function New-AdoWorkItem {
    param([string]$Type, [object[]]$Ops)
    $url  = $baseUrl + '/' + $project + '/_apis/wit/workitems/$' + ($Type -replace ' ','%20') + '?api-version=5.0'
    $body = ConvertTo-Json -InputObject @($Ops) -Depth 6
    try {
        return Invoke-RestMethod -Uri $url -Method Post -Body $body -ContentType 'application/json-patch+json' -UseDefaultCredentials
    } catch { Write-Host "  ERROR: $_"; return $null }
}

# ── Create work items ─────────────────────────────────────────────────
$createdFeatures = 0; $createdStories = 0; $createdTasks = 0
$errors          = [System.Collections.Generic.List[string]]::new()
$createdFeatureIds = [System.Collections.Generic.List[int]]::new()   # used by Step 4 cleanup

foreach ($feat in $selectedFeatures) {
    Write-Host ""; Write-Host ">> $($feat.Title)"
    $fOps = @(@{ op='add'; path='/fields/System.Title'; value=$feat.Title }, @{ op='add'; path='/fields/System.AreaPath'; value=$areaPath })
    if ($feat.Description) { $fOps += @{ op='add'; path='/fields/System.Description'; value=$feat.Description } }

    $fResult = New-AdoWorkItem -Type 'Feature' -Ops $fOps
    if (-not $fResult) { $errors.Add("FAILED Feature: $($feat.Title)"); continue }
    $createdFeatures++; $featUrl = $fResult.url
    $createdFeatureIds.Add($fResult.id)
    Write-Host "   Feature ID: $($fResult.id)"

    foreach ($story in $feat.Stories) {
        $sOps = @(
            @{ op='add'; path='/fields/System.Title';    value=$story.Title }
            @{ op='add'; path='/fields/System.AreaPath'; value=$areaPath }
            @{ op='add'; path='/relations/-'; value=@{ rel='System.LinkTypes.Hierarchy-Reverse'; url=$featUrl; attributes=@{} } }
        )
        if ($story.Description)        { $sOps += @{ op='add'; path='/fields/System.Description'; value=$story.Description } }
        if ($story.AcceptanceCriteria) { $sOps += @{ op='add'; path='/fields/Microsoft.VSTS.Common.AcceptanceCriteria'; value=$story.AcceptanceCriteria } }
        if ($null -ne $story.Points)   { $sOps += @{ op='add'; path='/fields/Microsoft.VSTS.Scheduling.StoryPoints'; value=$story.Points } }

        $sResult = New-AdoWorkItem -Type 'User Story' -Ops $sOps
        if (-not $sResult) { $errors.Add("  FAILED Story: $($story.Title)"); continue }
        $createdStories++; $storyUrl = $sResult.url
        Write-Host ("   Story {0}: {1}  ({2} tasks)" -f $sResult.id, $story.Title, $story.Tasks.Count)

        foreach ($task in $story.Tasks) {
            $tOps = @(
                @{ op='add'; path='/fields/System.Title';    value=$task.Title }
                @{ op='add'; path='/fields/System.AreaPath'; value=$areaPath }
                @{ op='add'; path='/relations/-'; value=@{ rel='System.LinkTypes.Hierarchy-Reverse'; url=$storyUrl; attributes=@{} } }
            )
            if ($task.Description)        { $tOps += @{ op='add'; path='/fields/System.Description'; value=$task.Description } }
            if ($null -ne $task.Estimate) { $tOps += @{ op='add'; path='/fields/Microsoft.VSTS.Scheduling.OriginalEstimate'; value=$task.Estimate } }
            if ($task.Activity)           { $tOps += @{ op='add'; path='/fields/Microsoft.VSTS.Common.Activity'; value=$task.Activity } }

            $tResult = New-AdoWorkItem -Type 'Task' -Ops $tOps
            if (-not $tResult) { $errors.Add("    FAILED Task: $($task.Title)"); continue }
            $createdTasks++
        }
    }
}

# ── Summary ───────────────────────────────────────────────────────────
Write-Host ""; Write-Host ("=" * 60)
Write-Host "Complete.  Features: $createdFeatures  Stories: $createdStories  Tasks: $createdTasks"
if ($errors.Count -gt 0) { Write-Host "Errors ($($errors.Count)):"; foreach ($e in $errors) { Write-Host "  $e" } }
Write-Host ""
Write-Host "Created Feature IDs (needed for Step 4 cleanup): $($createdFeatureIds -join ', ')"
Write-Host ("=" * 60)
```

---

## Step 4: Clean Up Rx/Pharmacy-Only Items (Optional)

Run this only if items were created before the Rx/pharmacy filter was in place, or if a targeted cleanup of a specific run is needed. Requires the feature IDs printed at the end of Step 3.

**IMPORTANT:** Always scope by feature ID — never by area path. Querying by area path will match pre-existing work items across all clients and can cause accidental deletions.

```powershell
# ── Set these to the Feature IDs printed at the end of Step 3 ────────
$featureIds = @(947191, 947238, 947345, 947372, 947384, 947424, 947456, 947498)  # replace with actual IDs

$baseUrl = 'REPLACE_WITH_ADO_BASE_URL'   # e.g. https://devops.yourorg.prod/TFS
$project = 'REPLACE_WITH_PROJECT_NAME'

# ── Collect all child stories and tasks under the specified features ──
$allChildIds = [System.Collections.Generic.List[int]]::new()

foreach ($fid in $featureIds) {
    $featUrl = "$baseUrl/$project/_apis/wit/workitems/$fid`?`$expand=relations&api-version=5.0"
    try {
        $feat     = Invoke-RestMethod -Uri $featUrl -UseDefaultCredentials
        $children = $feat.relations | Where-Object { $_.rel -eq 'System.LinkTypes.Hierarchy-Forward' }
        foreach ($c in $children) { $allChildIds.Add([int]($c.url -split '/')[-1]) }
    } catch { Write-Host "Could not fetch feature $fid`: $_" }
}

if ($allChildIds.Count -eq 0) { Write-Host "No child items found under the specified features."; return }
Write-Host "Found $($allChildIds.Count) child item(s) under the specified features."

# ── Fetch titles for all children (batches of 200) ───────────────────
$allItems = @()
$ids      = $allChildIds.ToArray()
for ($i = 0; $i -lt $ids.Count; $i += 200) {
    $batch    = $ids[$i..([Math]::Min($i+199, $ids.Count-1))]
    $idsParam = $batch -join ','
    $fetchUrl = $baseUrl + '/_apis/wit/workitems?ids=' + $idsParam + '&fields=System.Id,System.Title,System.WorkItemType&api-version=5.0'
    $allItems += (Invoke-RestMethod -Uri $fetchUrl -UseDefaultCredentials).value
}

# Also get grandchildren (tasks under stories) by fetching story relations
$storyIds = ($allItems | Where-Object { $_.fields.'System.WorkItemType' -eq 'User Story' }).id
foreach ($sid in $storyIds) {
    $storyUrl = "$baseUrl/$project/_apis/wit/workitems/$sid`?`$expand=relations&api-version=5.0"
    try {
        $story    = Invoke-RestMethod -Uri $storyUrl -UseDefaultCredentials
        $children = $story.relations | Where-Object { $_.rel -eq 'System.LinkTypes.Hierarchy-Forward' }
        foreach ($c in $children) { $allChildIds.Add([int]($c.url -split '/')[-1]) }
    } catch {}
}

# Re-fetch with grandchildren included
$ids      = $allChildIds | Select-Object -Unique
$allItems = @()
for ($i = 0; $i -lt $ids.Count; $i += 200) {
    $batch    = @($ids)[$i..([Math]::Min($i+199, $ids.Count-1))]
    $idsParam = $batch -join ','
    $fetchUrl = $baseUrl + '/_apis/wit/workitems?ids=' + $idsParam + '&fields=System.Id,System.Title,System.WorkItemType&api-version=5.0'
    $allItems += (Invoke-RestMethod -Uri $fetchUrl -UseDefaultCredentials).value
}

# ── Filter to Rx/pharmacy-only items ─────────────────────────────────
$toDelete = $allItems | Where-Object { $_.fields.'System.Title' -imatch 'rx.*(impl|only|specific)|pharmacy.*only' }

if ($toDelete.Count -eq 0) { Write-Host "No Rx/pharmacy-only items found — nothing to delete."; return }

Write-Host ""
Write-Host "Items to delete ($($toDelete.Count)):"
Write-Host ("─" * 72)
$toDelete | ForEach-Object { Write-Host ("[{0,-8}] {1,-12} {2}" -f $_.id, $_.fields.'System.WorkItemType', $_.fields.'System.Title') }
Write-Host ("─" * 72)

# ── Delete tasks first, then stories ────────────────────────────────
$deleted = 0; $failed = @()
foreach ($type in @('Task', 'User Story')) {
    foreach ($item in ($toDelete | Where-Object { $_.fields.'System.WorkItemType' -eq $type })) {
        $deleteUrl = $baseUrl + '/_apis/wit/workitems/' + $item.id + '?api-version=5.0'
        try {
            Invoke-RestMethod -Uri $deleteUrl -Method Delete -UseDefaultCredentials | Out-Null
            Write-Host "Deleted [$($item.id)] $($item.fields.'System.Title')"
            $deleted++
        } catch {
            Write-Host "ERROR [$($item.id)]: $_"
            $failed += $item.id
        }
    }
}

Write-Host ""
Write-Host "Done. Deleted $deleted item(s)$(if ($failed) { "  Failed: $($failed -join ', ')" })."
```

**To restore accidentally deleted items** (sends them back from the recycle bin):
```powershell
$idsToRestore = @(12345, 67890)   # replace with the IDs to restore
foreach ($id in $idsToRestore) {
    Invoke-RestMethod -Uri ($baseUrl + '/_apis/wit/recyclebin/' + $id + '?api-version=5.0') `
        -Method Patch -Body '{"isDeleted":false}' -ContentType 'application/json' -UseDefaultCredentials | Out-Null
    Write-Host "Restored $id"
}
```

---

## Error Handling

**Auth error (401/403):** Must be on corporate network or VPN. Windows NTLM requires domain connectivity.

**Work item type not found:** The ADO instance may use slightly different type names. If `Feature` or `User Story` fails, query available types:
```powershell
$typesUrl = $baseUrl + '/' + $project + '/_apis/wit/workitemtypes?api-version=5.0'
(Invoke-RestMethod -Uri $typesUrl -UseDefaultCredentials).value.name
```
Update the type name strings in `New-AdoWorkItem` calls accordingly.

**`System.LinkTypes.Hierarchy-Reverse` rejected:** Some ADO versions require the parent link to be added in a separate PATCH after creation. Create the item first, then PATCH the relation:
```powershell
$patchUrl  = $baseUrl + '/_apis/wit/workitems/' + $childId + '?api-version=5.0'
$patchBody = ConvertTo-Json -Depth 6 -InputObject @(@{
    op='add'; path='/relations/-'
    value=@{ rel='System.LinkTypes.Hierarchy-Reverse'; url=$parentUrl; attributes=@{} }
})
Invoke-RestMethod -Uri $patchUrl -Method Patch -Body $patchBody -ContentType 'application/json-patch+json' -UseDefaultCredentials
```

**Excel file locked (open in another app):** Close the file in Excel before running the skill.
