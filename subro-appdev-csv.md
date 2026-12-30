---
name: subro-appdev-csv
description: Creates a new Excel file (.xlsx) mirroring the 3-tab RDP Implementation Subro App Dev Spreadsheet. Searches ALL features and their child stories/tasks for a given client to find codes, passfile info, database name, and aliases, then saves to the desktop named after the client.
---

## When This Skill Applies

- User asks to create a new Subro implementation CSV
- User references the "Subro App Dev spreadsheet"
- User says "new subro implementation" or "subro app dev csv"

---

## Field Source Reference

Before running any steps, understand where each field value comes from:

### Tab 1: Feed Settings
| Field | Source |
|---|---|
| Contractual Code | Search ALL features/stories/tasks/comments for `ContractualClientCode` — often in a Feedcode Setup story or Rawlings Common story/comment |
| Contractual Name | Unknown — ask the user |
| Feed Code | Search ALL features/stories/tasks/comments for `FeedClientCode` — same sources as above |
| Feed Code Name | Unknown — ask the user |
| Database | Search ALL features/stories/tasks/comments for `@databaseName` in stored proc calls, or any "Database Creation" story title |
| Passfile Table | Search all feature children for any story/task titled "PassFiles" or "Pass File". If found and a comment confirms it was set up and loading → `history.passfile`. If story says no passfile or no story found → `N/A` |
| ICDBase | Always `ICD9_` |
| ICDCount | Always `27` |
| ICDFormatPad | Always `0` |
| IsNewClientFeed | Always `TRUE` |

### Tab 2: Aliases
| Field | Source |
|---|---|
| FeedAlias (FeedClientCode) | Same as Feed Code found above |
| MineDevAlias | Search `H:\` for an existing `RDP Implementation_{ClientName}*.xlsx` file and read the alias from the Aliases tab. If not found, derive as `MineDEV` + Database value. |
| ETLDevAlias | Same — read from existing file if found, otherwise look for `@ETLserverName` in stored proc calls in ADO task comments. If not found, derive as `ETLDEV` + Database. |
| MineQAAlias | Same — read from existing file if found, otherwise derive as `MINEQA` + Database. |
| ETLQAAlias | Same — read from existing file if found, otherwise derive as `ETLQA` + Database. |
| MineAlias | Same — read from existing file if found, otherwise derive as `MINE` + Database. |
| ETLAlias | Same — read from existing file if found, otherwise derive as `ETL` + Database. |

**Note:** Alias prefix casing varies by client. Always prefer reading from an existing `RDP Implementation_{ClientName}*.xlsx` file in the configured implementation files root folder over using the defaults above.

### Tab 3: 2-Feed
| Field | Source |
|---|---|
| AuditClientCode | Search ALL features/stories/tasks/comments for a table with `auditclientcode` header. Copy value exactly as-is (including NULL) |
| SubroClientCode | Same table — `subroclientcode`. Copy value exactly as-is |
| LegalClientCode | Same table — `legalclientcode`. Copy value exactly as-is |
| PharmacyClientCode | Same table — `pharmacyclientcode`. Copy value exactly as-is |
| Comment | Copy comment from table if one exists, otherwise leave blank |

**Note:** This table is most commonly found in the Rawlings Common story comments (a story titled "Rawlings Common addition to all environments" or similar). There may be multiple rows — write one spreadsheet row per data row in the table.

---

## Step 1: Ask for Client Name, Feature IDs, and ADO Connection Info

Send the user exactly this message:

> What is the client name for this implementation, and do you have the ADO Feature IDs to search? Also please provide your ADO base URL (e.g., `https://devops.yourorg.prod/TFS`), your project name, and the full path to your Subro App Dev template Excel file and your implementation files drive/folder.

Do not proceed until the user replies. Store the client name, feature IDs, `$baseUrl`, `$project`, `$templatePath`, and `$implFilesRoot` (the drive/folder where existing implementation files are stored, e.g., `H:\`).

---

## Step 2: Fetch All Features and Collect Child Work Item IDs

### Step 2a: If feature IDs were provided

Fetch all features and expand their relations to get child IDs. Replace `REPLACE_IDS` with the comma-separated list of feature IDs.

```powershell
$baseUrl = 'REPLACE_WITH_ADO_BASE_URL'   # e.g. https://devops.yourorg.prod/TFS
$ids     = 'REPLACE_IDS'

$features = (Invoke-RestMethod -Uri "$baseUrl/_apis/wit/workitems?ids=$ids&`$expand=relations&api-version=5.0" -UseDefaultCredentials).value

$allChildIds = @()
foreach ($f in $features) {
    $childRels = $f.relations | Where-Object { $_.rel -eq 'System.LinkTypes.Hierarchy-Forward' }
    if ($childRels.Count -gt 0) {
        $childIds = $childRels | ForEach-Object { ($_.url -split '/')[-1] }
        $allChildIds += $childIds
    }
}
Write-Host ("ALL_CHILD_IDS={0}" -f ($allChildIds -join ','))
```

### Step 2b: If no feature IDs were provided — search by client name

```powershell
$baseUrl    = 'REPLACE_WITH_ADO_BASE_URL'   # e.g. https://devops.yourorg.prod/TFS
$project    = 'REPLACE_WITH_PROJECT_NAME'
$clientName = 'REPLACE_CLIENT_NAME'

$wiql = @{
    query = "SELECT [System.Id],[System.Title] FROM WorkItems WHERE [System.TeamProject] = 'Rawlings' AND [System.WorkItemType] = 'Feature' AND [System.Title] CONTAINS '$clientName' ORDER BY [System.ChangedDate] DESC"
} | ConvertTo-Json

$result = Invoke-RestMethod -Uri "$baseUrl/$project/_apis/wit/wiql?api-version=5.0" -Method Post -Body $wiql -ContentType 'application/json' -UseDefaultCredentials
if ($result.workItems.Count -eq 0) {
    Write-Host "NO_FEATURES_FOUND"
} else {
    $ids      = ($result.workItems | Select-Object -First 30).id -join ','
    $features = (Invoke-RestMethod -Uri "$baseUrl/_apis/wit/workitems?ids=$ids&`$expand=relations&api-version=5.0" -UseDefaultCredentials).value
    $allChildIds = @()
    foreach ($f in $features) {
        Write-Host ("[{0}] {1}" -f $f.id, $f.fields.'System.Title')
        $childRels = $f.relations | Where-Object { $_.rel -eq 'System.LinkTypes.Hierarchy-Forward' }
        if ($childRels.Count -gt 0) {
            $childIds = $childRels | ForEach-Object { ($_.url -split '/')[-1] }
            $allChildIds += $childIds
        }
    }
    Write-Host ("ALL_CHILD_IDS={0}" -f ($allChildIds -join ','))
}
```

If `NO_FEATURES_FOUND`: tell the user and ask them to provide feature IDs manually.

---

## Step 3: Fetch Titles for All Child Work Items

Use the child IDs collected in Step 2. Fetch in batches of 50 if there are more than 50 IDs. Note any stories/tasks with titles matching:
- "Rawlings Common" / "RawlingsCommon" — likely has `FeedClientCode`, `ContractualClientCode`, and/or the 2-Feed code table
- "Feedcode Setup" / "Feed Code" — likely has `FeedClientCode` and `ContractualClientCode`
- "Client Configuration Setup" — likely has the 2-Feed code table in tasks or comments
- "PassFiles" / "Pass File" — determines Passfile Table value
- "Database Creation" / "Set up Client Settings" — likely has database name

```powershell
$baseUrl = 'REPLACE_WITH_ADO_BASE_URL'   # e.g. https://devops.yourorg.prod/TFS
$ids = 'REPLACE_ALL_CHILD_IDS'

# Fetch in batches of 50
$idList  = $ids -split ','
$batches = [Math]::Ceiling($idList.Count / 50)
for ($b = 0; $b -lt $batches; $b++) {
    $batch    = ($idList | Select-Object -Skip ($b * 50) -First 50) -join ','
    $items    = (Invoke-RestMethod -Uri "$baseUrl/_apis/wit/workitems?ids=$batch&fields=System.Id,System.Title,System.WorkItemType&api-version=5.0" -UseDefaultCredentials).value
    foreach ($item in $items) {
        Write-Host ("[{0}] [{1}] {2}" -f $item.id, $item.fields.'System.WorkItemType', $item.fields.'System.Title')
    }
}
```

After reviewing the titles, identify the IDs of stories/tasks most likely to contain code data and proceed to Step 4.

---

## Step 4: Pull Codes from Identified Stories, Their Tasks, and Comments

For each story identified in Step 3, fetch its full description, any child tasks, and all comments. Search all content for the code table and free-text codes.

Replace `REPLACE_STORY_IDS` with the comma-separated IDs of the identified stories.

```powershell
$baseUrl   = 'REPLACE_WITH_ADO_BASE_URL'   # e.g. https://devops.yourorg.prod/TFS
$storyIds  = @(REPLACE_STORY_IDS)   # e.g. @(853984, 822714, 845002)

function Strip-Html {
    param([string]$html)
    if (-not $html) { return '' }
    ($html -replace '<[^>]+>','' -replace '&amp;','&' -replace '&nbsp;',' ' `
        -replace '&lt;','<' -replace '&gt;','>' -replace '&#\d+;','').Trim()
}

function Parse-CodeTable {
    param([string]$html, [string]$sourceLabel)
    if (-not $html) { return }
    $tdMatches = [regex]::Matches($html, '<td[^>]*>(.*?)</td>',
        [System.Text.RegularExpressions.RegexOptions]::Singleline)
    $cells = $tdMatches | ForEach-Object {
        ($_.Groups[1].Value -replace '<[^>]+>','').Trim() `
            -replace '&amp;','&' -replace '&nbsp;',' ' -replace '&lt;','<' -replace '&gt;','>'
    }
    if ($cells.Count -lt 2) { return }

    $hdrIdx = @{ feed=-1; contractual=-1; audit=-1; subro=-1; legal=-1; pharm=-1; comment=-1 }
    for ($c = 0; $c -lt [Math]::Min($cells.Count, 10); $c++) {
        $h = $cells[$c].ToLower()
        if ($h -match 'feedclientcode|feed')               { $hdrIdx['feed']        = $c }
        if ($h -match 'contractualclientcode|contractual')  { $hdrIdx['contractual'] = $c }
        if ($h -match 'auditclientcode|audit')              { $hdrIdx['audit']       = $c }
        if ($h -match 'subroclientcode|subro')              { $hdrIdx['subro']       = $c }
        if ($h -match 'legalclientcode|legal')              { $hdrIdx['legal']       = $c }
        if ($h -match 'pharmacyclientcode|pharm')           { $hdrIdx['pharm']       = $c }
        if ($h -match 'comment')                            { $hdrIdx['comment']     = $c }
    }

    $colCount = ($hdrIdx.Values | Where-Object { $_ -ge 0 }).Count
    if ($colCount -eq 0) { return }

    $maxIdx  = ($hdrIdx.Values | Measure-Object -Maximum).Maximum
    $numCols = $maxIdx + 1

    $rowNum = 0
    for ($i = $numCols; ($i + $numCols - 1) -lt $cells.Count; $i += $numCols) {
        $rowNum++
        $feed        = if ($hdrIdx['feed']        -ge 0) { $cells[$i + $hdrIdx['feed']]        } else { '' }
        $contractual = if ($hdrIdx['contractual'] -ge 0) { $cells[$i + $hdrIdx['contractual']] } else { '' }
        $audit       = if ($hdrIdx['audit']       -ge 0) { $cells[$i + $hdrIdx['audit']]       } else { '' }
        $subro       = if ($hdrIdx['subro']       -ge 0) { $cells[$i + $hdrIdx['subro']]       } else { '' }
        $legal       = if ($hdrIdx['legal']       -ge 0) { $cells[$i + $hdrIdx['legal']]       } else { '' }
        $pharm       = if ($hdrIdx['pharm']       -ge 0) { $cells[$i + $hdrIdx['pharm']]       } else { '' }
        $comment     = if ($hdrIdx['comment']     -ge 0) { $cells[$i + $hdrIdx['comment']]     } else { '' }
        Write-Host ("SOURCE={0} | ROW{1}: feed={2} | contractual={3} | audit={4} | subro={5} | legal={6} | pharm={7} | comment={8}" `
            -f $sourceLabel, $rowNum, $feed, $contractual, $audit, $subro, $legal, $pharm, $comment)
    }
}

function Parse-CodesFreeText {
    param([string]$text, [string]$sourceLabel)
    if (-not $text) { return }
    $patterns = @{
        'CONTRACTUAL_CODE' = '(?i)contractual\s*client\s*code[\s:=]+([^\s,\r\n]+)'
        'FEED_CODE'        = '(?i)feed\s*client\s*code[\s:=]+([^\s,\r\n]+)'
        'AUDIT_CODE'       = '(?i)audit\s*client\s*code[\s:=]+([^\s,\r\n]+)'
        'SUBRO_CODE'       = '(?i)subro\s*client\s*code[\s:=]+([^\s,\r\n]+)'
        'LEGAL_CODE'       = '(?i)legal\s*client\s*code[\s:=]+([^\s,\r\n]+)'
        'PHARM_CODE'       = '(?i)pharmacy\s*client\s*code[\s:=]+([^\s,\r\n]+)'
        'CONTRACTUAL2'     = '(?i)contractualclientcode[\s:=]+([^\s,\r\n]+)'
        'FEED2'            = '(?i)feedclientcode[\s:=]+([^\s,\r\n]+)'
        'FEEDCODE_SETUP'   = '(?i)feedcode\s+([^\s]+)\s+under\s+the\s+([^\s]+)\s+ContractualClientCode'
        'DATABASE'         = '@databaseName\s*=\s*''([^'']+)'''
        'ETL_ALIAS'        = '@ETLserverName\s*=\s*''([^'']+)'''
    }
    foreach ($key in $patterns.Keys) {
        $m = [regex]::Match($text, $patterns[$key])
        if ($m.Success) {
            if ($key -eq 'FEEDCODE_SETUP') {
                Write-Host ("FEED_CODE={0} | SOURCE={1}" -f $m.Groups[1].Value.Trim(), $sourceLabel)
                Write-Host ("CONTRACTUAL_CODE={0} | SOURCE={1}" -f $m.Groups[2].Value.Trim(), $sourceLabel)
            } else {
                Write-Host ("{0}={1} | SOURCE={2}" -f $key, $m.Groups[1].Value.Trim(), $sourceLabel)
            }
        }
    }
}

foreach ($storyId in $storyIds) {
    $storyFull  = Invoke-RestMethod -Uri "$baseUrl/_apis/wit/workitems/${storyId}?`$expand=relations&api-version=5.0" -UseDefaultCredentials
    $storyTitle = $storyFull.fields.'System.Title'
    Write-Host ("STORY_ID={0} TITLE={1}" -f $storyId, $storyTitle)

    Parse-CodeTable     -html $storyFull.fields.'System.Description' -sourceLabel "story:$storyId"
    Parse-CodesFreeText -text (Strip-Html $storyFull.fields.'System.Description') -sourceLabel "story:$storyId"

    # Child tasks
    $childRels = $storyFull.relations | Where-Object { $_.rel -eq 'System.LinkTypes.Hierarchy-Forward' }
    if ($childRels.Count -gt 0) {
        $childIds   = ($childRels | ForEach-Object { ($_.url -split '/')[-1] }) -join ','
        $childItems = (Invoke-RestMethod -Uri "$baseUrl/_apis/wit/workitems?ids=$childIds&fields=System.Id,System.Title,System.Description&api-version=5.0" -UseDefaultCredentials).value
        foreach ($child in $childItems) {
            $lbl = "task:$($child.id)"
            Parse-CodeTable     -html $child.fields.'System.Description' -sourceLabel $lbl
            Parse-CodesFreeText -text (Strip-Html $child.fields.'System.Description') -sourceLabel $lbl
            # Comments on tasks
            $taskComments = Invoke-RestMethod -Uri "$baseUrl/_apis/wit/workitems/$($child.id)/comments?api-version=5.0-preview" -UseDefaultCredentials
            if ($taskComments.count -gt 0) {
                $ci = 0
                foreach ($tc in $taskComments.comments) {
                    $ci++
                    $lbl2 = "task:$($child.id):comment:$ci"
                    Parse-CodeTable     -html $tc.text      -sourceLabel $lbl2
                    Parse-CodesFreeText -text (Strip-Html $tc.text) -sourceLabel $lbl2
                }
            }
        }
    }

    # Story comments
    $comments = Invoke-RestMethod -Uri "$baseUrl/_apis/wit/workitems/${storyId}/comments?api-version=5.0-preview" -UseDefaultCredentials
    if ($comments.count -gt 0) {
        $i = 0
        foreach ($c in $comments.comments) {
            $i++
            $lbl = "story:$storyId:comment:$i"
            Parse-CodeTable     -html $c.text             -sourceLabel $lbl
            Parse-CodesFreeText -text (Strip-Html $c.text) -sourceLabel $lbl
        }
    }
}

Write-Host "PARSE_COMPLETE"
```

**After running, note internally:**
- `FEED_CODE=` or `feed=` from ROW lines → FeedClientCode (Tab 1 Feed Code, Tab 2 FeedAlias)
- `CONTRACTUAL_CODE=` or `contractual=` → ContractualClientCode (Tab 1 Contractual Code)
- `DATABASE=` → Database name (Tab 1 Database, and used to derive aliases)
- `ETL_ALIAS=` → ETLDevAlias confirmed value
- `audit=`, `subro=`, `legal=`, `pharm=`, `comment=` from ROW lines → Tab 3: 2-Feed rows

Then proceed to Step 4b.

---

## Step 4b: Determine Passfile Table Value

Look at any story/task titles from Step 3 that contain "PassFile" or "Pass File":
- If a child task titled "Pass File Development" or "Pass File Review" exists AND any comment on those tasks confirms the passfile is set up and loading → `history.passfile`
- If description/comments say "no passfile" or no PassFile story exists → `N/A`
- If unclear, check comments on the PassFiles story and its child tasks before deciding.

---

## Step 5: Collect Remaining Fields from User

Only ask for fields that could not be found automatically. Send exactly this message (omit any field already found, pre-fill found values):

---

Please provide values for the following fields. Leave any field blank if not applicable.

- **Contractual Name:** *(could not be auto-populated)*
- **Feed Code Name:** *(could not be auto-populated)*
- **Database:** *(could not be auto-populated — only if not found in ADO)*

---

Do not proceed until the user replies.

---

## Step 6: Write Excel File to Desktop (3 Tabs)

Substitute all values and run the block below. All `REPLACE_*` placeholders must be filled before running.

- Aliases: if no existing H:\ file found, use prefix + Database (e.g. `ETLDEVSamaritanHealth`)
- ICDBase, ICDCount, ICDFormatPad, IsNewClientFeed are always fixed
- Passfile Table: `history.passfile` or `N/A` from Step 4b
- 2-Feed rows: one row per data row found in Step 4 — copy values exactly as-is (including NULL)

```powershell
$clientName      = 'REPLACE_CLIENT_NAME'
$contractualCode = 'REPLACE_CONTRACTUAL_CODE'
$contractualName = 'REPLACE_CONTRACTUAL_NAME'
$feedCode        = 'REPLACE_FEED_CODE'
$feedCodeName    = 'REPLACE_FEED_CODE_NAME'
$database        = 'REPLACE_DATABASE'
$passfileTable   = 'REPLACE_PASSFILE_TABLE'   # history.passfile or N/A
$icdBase         = 'ICD9_'
$icdCount        = '27'
$icdFormatPad    = '0'
$isNewClientFeed = 'TRUE'

$feedAlias    = $feedCode   # same as Feed Code

# Search H:\ for an existing implementation file to get correct alias casing
$existingFile = Get-ChildItem -Path 'REPLACE_IMPL_FILES_ROOT' -Filter "RDP Implementation_*$clientName*.xlsx" -ErrorAction SilentlyContinue | Select-Object -First 1
if ($existingFile -and $database) {
    $xlookup = New-Object -ComObject Excel.Application
    $xlookup.Visible = $false; $xlookup.DisplayAlerts = $false
    try {
        $wbLookup = $xlookup.Workbooks.Open($existingFile.FullName)
        $wsAlias  = $wbLookup.Worksheets | Where-Object { $_.Name -match 'Alias' } | Select-Object -First 1
        if ($wsAlias) {
            $mineDevAlias = $wsAlias.Cells.Item(2, 2).Text
            $etlDevAlias  = $wsAlias.Cells.Item(2, 3).Text
            $mineQAAlias  = $wsAlias.Cells.Item(2, 4).Text
            $etlQAAlias   = $wsAlias.Cells.Item(2, 5).Text
            $mineAlias    = $wsAlias.Cells.Item(2, 6).Text
            $etlAlias     = $wsAlias.Cells.Item(2, 7).Text
            Write-Host ("Aliases read from existing file: {0}" -f $existingFile.FullName)
        }
        $wbLookup.Close($false)
    } finally {
        $xlookup.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xlookup) | Out-Null
    }
} else {
    # Derive from database name — prefix casing confirmed via @ETLserverName in ADO if available
    $mineDevAlias = "MineDEV$database"
    $etlDevAlias  = "ETLDEV$database"
    $mineQAAlias  = "MINEQA$database"
    $etlQAAlias   = "ETLQA$database"
    $mineAlias    = "MINE$database"
    $etlAlias     = "ETL$database"
}

# 2-Feed rows — one array entry per data row from Step 4
# Use List[string[]] to avoid PowerShell indexing single arrays as chars
$twoFeedRows = [System.Collections.Generic.List[string[]]]@()
$twoFeedRows.Add([string[]]@('REPLACE_AUDIT_1', 'REPLACE_SUBRO_1', 'REPLACE_LEGAL_1', 'REPLACE_PHARM_1', 'REPLACE_COMMENT_1'))
# Add more rows: $twoFeedRows.Add([string[]]@('AUDIT_2', 'SUBRO_2', 'LEGAL_2', 'PHARM_2', 'COMMENT_2'))

$templatePath = 'REPLACE_WITH_TEMPLATE_PATH'   # full path to your Subro App Dev template Excel file
$excel = New-Object -ComObject Excel.Application
$excel.Visible       = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Open($templatePath)

    $ws1 = $wb.Worksheets.Item(1)
    $ws1.Cells.Item(2,  1).Value2 = $contractualCode
    $ws1.Cells.Item(2,  2).Value2 = $contractualName
    $ws1.Cells.Item(2,  3).Value2 = $feedCode
    $ws1.Cells.Item(2,  4).Value2 = $feedCodeName
    $ws1.Cells.Item(2,  5).Value2 = $database
    $ws1.Cells.Item(2,  6).Value2 = $passfileTable
    $ws1.Cells.Item(2,  7).Value2 = $icdBase
    $ws1.Cells.Item(2,  8).Value2 = $icdCount
    $ws1.Cells.Item(2,  9).Value2 = $icdFormatPad
    $ws1.Cells.Item(2, 10).Value2 = $isNewClientFeed

    $ws2 = $wb.Worksheets.Item(2)
    $ws2.Cells.Item(2, 1).Value2 = $feedAlias
    $ws2.Cells.Item(2, 2).Value2 = $mineDevAlias
    $ws2.Cells.Item(2, 3).Value2 = $etlDevAlias
    $ws2.Cells.Item(2, 4).Value2 = $mineQAAlias
    $ws2.Cells.Item(2, 5).Value2 = $etlQAAlias
    $ws2.Cells.Item(2, 6).Value2 = $mineAlias
    $ws2.Cells.Item(2, 7).Value2 = $etlAlias

    $ws3 = $wb.Worksheets.Item(3)
    $row = 2
    foreach ($r in $twoFeedRows) {
        $ws3.Cells.Item($row, 1).Value2 = [string]$r[0]
        $ws3.Cells.Item($row, 2).Value2 = [string]$r[1]
        $ws3.Cells.Item($row, 3).Value2 = [string]$r[2]
        $ws3.Cells.Item($row, 4).Value2 = [string]$r[3]
        $ws3.Cells.Item($row, 5).Value2 = [string]$r[4]
        $row++
    }

    $desktopPath = [Environment]::GetFolderPath('Desktop')
    $safeClient  = $clientName -replace '[\\/:*?"<>|]', '_'
    $outPath     = Join-Path $desktopPath "RDP Implementation_$safeClient.xlsx"
    $wb.SaveAs($outPath, 51)
    Write-Host ("Saved to: {0}" -f $outPath)
} finally {
    $wb.Close($false)
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
```

After running, confirm the file path to the user.
