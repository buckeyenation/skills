---
name: feature-stories-csv
description: Prompts for a Feature ID, fetches all child User Stories, and exports all fields to a CSV on the desktop named Feature_{ID}_Stories.csv.
type: reference
---

## When This Skill Applies

- User asks to pull stories from a feature, export feature stories, or list stories under a feature
- User mentions a Feature ID and wants a CSV or list of its stories

## Step 1: Ask for Feature ID and ADO Connection Info

Ask the user for:
1. **Feature ID** — the ADO Feature ID to export
2. **ADO base URL** — e.g., `https://devops.yourorg.prod/TFS` or `https://dev.azure.com/yourorg`
3. **Project name** — the ADO project name (e.g., `MyProject`)

Store as `$featureId`, `$baseUrl`, `$project`.

## Step 2: Fetch Child Story IDs

Try WIQL first with `System.Parent` filter.

```powershell
$baseUrl   = 'REPLACE_WITH_ADO_BASE_URL'   # e.g. https://devops.yourorg.prod/TFS
$project   = 'REPLACE_WITH_PROJECT_NAME'
$wiqlUrl   = "$baseUrl/$project/_apis/wit/wiql?api-version=2.0"

$wiql = @"
SELECT [System.Id]
FROM WorkItems
WHERE [System.WorkItemType] = 'User Story'
AND [System.Parent] = $featureId
ORDER BY [System.Id]
"@

$body       = @{ query = $wiql } | ConvertTo-Json
$wiqlResult = Invoke-RestMethod -Uri $wiqlUrl -Method Post `
    -Body $body -ContentType 'application/json' -UseDefaultCredentials
$ids = $wiqlResult.workItems.id
```

**If `$ids` is empty**, fall back to the relations API — `System.Parent` may not be supported on this ADO version:

```powershell
$featureUrl = "$baseUrl/$project/_apis/wit/workitems/$featureId`?`$expand=relations&api-version=5.0"
$feature    = Invoke-RestMethod -Uri $featureUrl -UseDefaultCredentials
$childLinks = $feature.relations | Where-Object { $_.rel -eq 'System.LinkTypes.Hierarchy-Forward' }
$ids        = $childLinks | ForEach-Object { [int]($_.url -split '/')[-1] }
# After batch fetch below, filter to WorkItemType = 'User Story'
```

Also use the relations fallback to get the Feature title for the output file name:

```powershell
$featureTitle = $feature.fields.'System.Title'
```

If the WIQL path succeeded, fetch the feature title separately:

```powershell
$featureUrl   = "$baseUrl/$project/_apis/wit/workitems/$featureId`?api-version=5.0"
$featureTitle = (Invoke-RestMethod -Uri $featureUrl -UseDefaultCredentials).fields.'System.Title'
```

## Step 3: Batch-Fetch Story Details

Fetch all relevant fields in batches of 200. Use the `?ids=` query param form (the `workItemsBatch` endpoint returns 404 on this ADO instance).

```powershell
$fields = 'System.Id,System.Title,System.State,System.AssignedTo,System.AreaPath,' +
          'System.IterationPath,System.WorkItemType,System.Tags,System.CreatedDate,' +
          'System.ChangedDate,Microsoft.VSTS.Common.ActivatedDate,' +
          'Microsoft.VSTS.Common.ClosedDate,Microsoft.VSTS.Scheduling.StoryPoints,' +
          'Microsoft.VSTS.Scheduling.OriginalEstimate,Microsoft.VSTS.Scheduling.CompletedWork,' +
          'Microsoft.VSTS.Scheduling.RemainingWork,System.Parent'

$allItems = @()
for ($i = 0; $i -lt $ids.Count; $i += 200) {
    $batch    = $ids[$i..([Math]::Min($i + 199, $ids.Count - 1))]
    $fetchUrl = "$baseUrl/_apis/wit/workitems?ids=$($batch -join ',')&fields=$fields&api-version=5.0"
    $allItems += (Invoke-RestMethod -Uri $fetchUrl -UseDefaultCredentials).value
}

# If using relations fallback, filter to User Stories only (any area path)
$stories = $allItems | Where-Object {
    $_.fields.'System.WorkItemType' -eq 'User Story'
}
# If using WIQL path, no filtering needed
$stories = $allItems
```

## Step 4: Build Output Rows

```powershell
$rows = foreach ($s in $stories) {
    $f = $s.fields
    [PSCustomObject]@{
        Id               = $s.id
        Title            = $f.'System.Title'
        State            = $f.'System.State'
        AssignedTo       = $f.'System.AssignedTo'.displayName
        AreaPath         = $f.'System.AreaPath'
        IterationPath    = $f.'System.IterationPath'
        StoryPoints      = $f.'Microsoft.VSTS.Scheduling.StoryPoints'
        OriginalEstimate = $f.'Microsoft.VSTS.Scheduling.OriginalEstimate'
        CompletedWork    = $f.'Microsoft.VSTS.Scheduling.CompletedWork'
        RemainingWork    = $f.'Microsoft.VSTS.Scheduling.RemainingWork'
        Tags             = $f.'System.Tags'
        CreatedDate      = if ($f.'System.CreatedDate') { ([datetime]$f.'System.CreatedDate').ToString('yyyy-MM-dd') } else { '' }
        ActivatedDate    = if ($f.'Microsoft.VSTS.Common.ActivatedDate') { ([datetime]$f.'Microsoft.VSTS.Common.ActivatedDate').ToString('yyyy-MM-dd') } else { '' }
        ClosedDate       = if ($f.'Microsoft.VSTS.Common.ClosedDate') { ([datetime]$f.'Microsoft.VSTS.Common.ClosedDate').ToString('yyyy-MM-dd') } else { '' }
        ChangedDate      = if ($f.'System.ChangedDate') { ([datetime]$f.'System.ChangedDate').ToString('yyyy-MM-dd') } else { '' }
        ParentId         = $f.'System.Parent'
    }
} | Sort-Object State, Id
```

## Step 5: Display Summary and Export CSV

Print a summary to the console, then export to desktop.

```powershell
Write-Host ""
Write-Host "Feature $featureId: $featureTitle"
Write-Host "Stories found: $($rows.Count)"
Write-Host ""

# State summary
$rows | Group-Object State | Sort-Object Name | ForEach-Object {
    Write-Host ("  {0,-20} {1}" -f $_.Name, $_.Count)
}
Write-Host ""

# Export CSV
$safeName = $featureTitle -replace '[\\/:*?"<>|]', '_'
$csvPath  = "C:\Users\$env:USERNAME\Desktop\Feature_${featureId}_Stories.csv"
$v = 2
while (Test-Path $csvPath) { $csvPath = "C:\Users\$env:USERNAME\Desktop\Feature_${featureId}_Stories_v$v.csv"; $v++ }

$rows | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8
Write-Host "Exported: $csvPath"
```

## Error Handling

**No stories returned from WIQL**: `System.Parent` filter may not be supported — use the relations API fallback in Step 2.

**Feature ID not found (404)**: Confirm the ID is correct and the user is on corporate network or VPN.

**Auth error (401/403)**: Must be on corporate network or VPN. Windows NTLM requires domain connectivity.

**`$ids` is empty after relations fallback**: Feature has no child work items. Confirm the Feature ID with the user.
