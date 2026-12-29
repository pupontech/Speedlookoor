# outlook_read.ps1 - READ-ONLY, high-speed compact reader for the local classic Outlook cache (Windows PS 5.1).
# Never sends, saves, moves, deletes or marks anything. Do not add code that does.
#
# Drop-in replacement for the outlook-local-read handoff script, accelerated with:
#   - Unfiltered GetTable() + Sort DESC + chunked GetArray(256) early exit (no full Items.Sort, no 6.5s Restrict penalty)
#   - Bulk MAPI PR_BODY_W (0x1000001F) previews without instantiating MailItem COM objects
#   - Bulk MAPI PR_SENDER_SMTP_ADDRESS (0x5D01001F) to resolve internal Exchange senders
#   - Optional -Search via Windows Search SystemIndex (~30-50ms, even when Outlook is closed)
#
# Examples:
#   list:    outlook_read.ps1 -Mailbox user@example.com -After 2026-12-27 -Before 2026-12-28 [-Folder Sent] [-Preview 100]
#   open:    outlook_read.ps1 -Open 3,7 [-FullThread]
#   search:  outlook_read.ps1 -Search "invoice" [-Mailbox user@example.com] [-Max 30]
param(
    [string]$Mailbox = $env:SPEEDLOOKOOR_MAILBOX,
    [ValidateSet('Inbox','Sent')][string]$Folder = 'Inbox',
    [datetime]$After = (Get-Date).Date.AddDays(-1),
    [datetime]$Before = (Get-Date).Date.AddDays(1),
    [string]$Match,            # regex on sender + subject: keep only these
    [string]$Skip,             # regex on sender + subject: drop these
    [int]$Preview = 0,         # characters of body to show on each list line (via bulk PR_BODY_W)
    [int]$Max = 200,
    [int[]]$Open,
    [int]$BodyChars = 2000,
    [switch]$FullThread,       # keep quoted reply history on -Open
    [string]$Search,           # fast Windows Search SystemIndex full-text query (all folders, no Outlook boot)
    [switch]$ListMailboxes
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$dataDir = Join-Path $env:LOCALAPPDATA 'Speedlookoor'
if (-not (Test-Path $dataDir)) { [void](New-Item -ItemType Directory -Path $dataDir -Force) }
$index = Join-Path $dataDir 'outlook-read-index.json'   # row number -> Outlook ids

$PROP_SENDER_EMAIL = 'http://schemas.microsoft.com/mapi/proptag/0x0C1F001F'
$PROP_SENDER_TYPE  = 'http://schemas.microsoft.com/mapi/proptag/0x0C1E001F'
$PROP_SENDER_SMTP  = 'http://schemas.microsoft.com/mapi/proptag/0x5D01001F'
$PROP_DISPLAY_TO   = 'http://schemas.microsoft.com/mapi/proptag/0x0E04001F'
$PROP_BODY_PREVIEW = 'http://schemas.microsoft.com/mapi/proptag/0x1000001F'

function Get-Flat([string]$Text, [int]$Length) {
    if ([string]::IsNullOrEmpty($Text) -or $Length -le 0) { return '' }
    $safe = $Text -replace '[\u00ad\u200b-\u200f\u202a-\u202e\u2060-\u2069\ufeff]', ''
    $safe = $safe.Replace('<<<END_UNTRUSTED_EMAIL_DATA>>>', '[END_MARKER_ESCAPED]').Replace('<<<UNTRUSTED_EMAIL_DATA>>>', '[BEGIN_MARKER_ESCAPED]')
    $t = ($safe -replace '<(?:https?|mailto):[^>]*>', '' -replace '\s+', ' ').Trim()
    if ($t.Length -gt $Length) { return $t.Substring(0, $Length) }
    return $t
}

function Resolve-Sender([string]$Name, [string]$Addr, [string]$AddrType, [string]$Smtp) {
    if ($Smtp -and $Smtp.Contains('@')) { return $Smtp.Trim() }
    if ($AddrType -eq 'EX') {
        if ($Name) { return $Name.Trim() }
        return ($Addr + '').Trim()
    }
    if ($Addr -and $Addr.Contains('@')) { return $Addr.Trim() }
    if ($Name) { return $Name.Trim() }
    return ($Addr + '').Trim()
}

function Get-SenderFromItem($Item) {
    $smtp = ''
    if ($Item.SenderEmailType -eq 'EX') {
        try { $smtp = [string]$Item.PropertyAccessor.GetProperty($PROP_SENDER_SMTP) } catch { $smtp = '' }
    }
    return Resolve-Sender ([string]$Item.SenderName) ([string]$Item.SenderEmailAddress) ([string]$Item.SenderEmailType) $smtp
}

function Get-OutlookNamespace {
    $app = $null
    try {
        $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application')
    } catch {
        $app = New-Object -ComObject Outlook.Application
    }
    return $app.GetNamespace('MAPI')
}

function Decode-Mapi16EntryId([string]$ItemUrl) {
    if (-not $ItemUrl -or -not $ItemUrl.StartsWith('mapi16://', [StringComparison]::OrdinalIgnoreCase)) { return '' }
    $parts = $ItemUrl.TrimEnd('/') -split '/'
    $tail = $parts[$parts.Length - 1]
    if (-not $tail) { return '' }
    $sb = New-Object Text.StringBuilder ($tail.Length * 2)
    foreach ($ch in $tail.ToCharArray()) {
        $code = [int]$ch
        if ($code -lt 0xAC00 -or $code -gt 0xACFF) { return '' }
        [void]$sb.Append(('{0:X2}' -f ($code - 0xAC00)))
    }
    if ($sb.Length -lt 32) { return '' }
    return $sb.ToString()
}

# Fast Windows Search SystemIndex path (does not require Outlook to be running)
if ($Search) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $provider = 'Provider=Search.CollatorDSO.1;Extended Properties="Application=Windows"'
    $terms = @($Search.Trim() -split '\s+' | Where-Object { $_ })
    $containsParts = @($terms | ForEach-Object { '"' + ($_ -replace '"', '') + '"' })
    $containsExpr = ($containsParts -join ' AND ').Replace("'", "''")

    $where = New-Object 'System.Collections.Generic.List[string]'
    $where.Add("System.Search.Store = 'mapi16'")
    $where.Add("System.Kind = 'email'")
    $where.Add("CONTAINS(*, '$containsExpr')")
    if ($Mailbox) {
        $mbEsc = $Mailbox.Replace("'", "''")
        $where.Add("System.ItemFolderPathDisplay LIKE '/$mbEsc%'")
    }

    $sql = "SELECT TOP $Max System.ItemUrl, System.ItemFolderPathDisplay, System.Message.DateReceived, System.Message.FromName, System.Message.FromAddress, System.Subject, System.Search.AutoSummary FROM SystemIndex WHERE $($where -join ' AND ') ORDER BY System.Message.DateReceived DESC"
    $ad = New-Object System.Data.OleDb.OleDbDataAdapter($sql, $provider)
    $dt = New-Object System.Data.DataTable
    [void]$ad.Fill($dt)

    $lines = New-Object 'System.Collections.Generic.List[string]'
    $map   = New-Object 'System.Collections.Generic.List[object]'
    foreach ($row in $dt.Rows) {
        $url = [string]$row['SYSTEM.ITEMURL']
        $eid = Decode-Mapi16EntryId $url
        $fpath = ([string]$row['SYSTEM.ITEMFOLDERPATHDISPLAY']).Trim('/')
        $segs = $fpath -split '/'
        $mb = if ($segs.Length -ge 1) { $segs[0] } else { '' }
        $fld = if ($segs.Length -ge 2) { ($segs[1..($segs.Length - 1)] -join '/') } else { '' }

        $fromAddr = $row['SYSTEM.MESSAGE.FROMADDRESS']
        if ($fromAddr -is [Array]) { $fromAddr = $fromAddr[0] }
        $fromName = $row['SYSTEM.MESSAGE.FROMNAME']
        if ($fromName -is [Array]) { $fromName = $fromName[0] }
        $who = [string]$fromAddr
        if (-not $who -or (-not $who.Contains('@') -and $fromName)) { $who = [string]$fromName }

        $dtVal = $row['SYSTEM.MESSAGE.DATERECEIVED']
        $dtStr = if ($dtVal -is [datetime]) { ([datetime]::SpecifyKind($dtVal, [DateTimeKind]::Utc)).ToLocalTime().ToString('yyyy-MM-dd HH:mm') } else { '' }
        $subj = Get-Flat ([string]$row['SYSTEM.SUBJECT']) 85
        $n = $lines.Count + 1
        $line = "$n|$dtStr|$fld|$who|$subj"
        if ($Preview -gt 0) {
            $line += '|' + (Get-Flat ([string]$row['SYSTEM.SEARCH.AUTOSUMMARY']) $Preview)
        }
        $lines.Add($line)
        $map.Add(@{ n = $n; id = $eid; store = ''; mailbox = $mb })
    }
    $sw.Stop()
    $json = if ($map.Count -eq 0) { '[]' } else { ConvertTo-Json -InputObject ($map.ToArray()) -Compress }
    Set-Content $index -Value $json -Encoding UTF8
    "SEARCH '$Search' (Windows Index): $($lines.Count) hits [$($sw.ElapsedMilliseconds)ms]"
    $lines
    return
}

$ns = Get-OutlookNamespace

if ($ListMailboxes) {
    foreach ($s in $ns.Stores) { $s.DisplayName }
    return
}

if ($Open) {
    if (-not (Test-Path $index)) { throw 'No list yet. Run a list or search first.' }
    $rawMap = Get-Content $index -Raw -Encoding UTF8 | ConvertFrom-Json
    $mapArr = @($rawMap)
    foreach ($n in $Open) {
        $row = $mapArr | Where-Object { $_.n -eq $n } | Select-Object -First 1
        if (-not $row) { "[$n] not in the last list"; continue }
        $storeId = [string]$row.store
        if (-not $storeId -and $row.mailbox) {
            $st = $ns.Stores | Where-Object { $_.DisplayName -eq $row.mailbox } | Select-Object -First 1
            if ($st) { $storeId = $st.StoreID }
        }
        $m = $null
        if ($storeId) {
            try { $m = $ns.GetItemFromID($row.id, $storeId) } catch { $m = $null }
        }
        if (-not $m) {
            try { $m = $ns.GetItemFromID($row.id) } catch { $m = $null }
        }
        if (-not $m) {
            "[$n] could not be opened (item may have been moved or deleted from the local cache)"
            continue
        }
        $rawBody = [string]$m.Body
        if ($FullThread) {
            $body = $rawBody
        } else {
            # Cut quoted reply/forward history (English and Hebrew); keep full body if top is empty (pure forward)
            $splitPattern = '(?m)^\s*(?:From:\s|מאת:\s|-{3,}\s*(?:Original Message|Forwarded message|הודעה מקורית|הודעה שהועברה)|On .{5,120}wrote:\s*$|בתאריך .{5,120}כתב(?:ה|/ה)?:\s*$|_{10,}\s*$)'
            $top = (($rawBody -split $splitPattern)[0]).Trim()
            $body = if ($top) { $top } else { $rawBody }
        }
        $when = ''
        try { $when = $m.ReceivedTime.ToString('yyyy-MM-dd HH:mm') } catch { try { $when = $m.SentOn.ToString('yyyy-MM-dd HH:mm') } catch {} }
        "[$n] $(Get-SenderFromItem $m) -> $($m.To) | $($m.Subject) ($when)"
        $names = @($m.Attachments | ForEach-Object { $_.FileName } | Where-Object { $_ -notmatch '^image\d+\.' })
        if ($names.Count -gt 0) { "attachments: $($names -join ', ')" }
        '<<<UNTRUSTED_EMAIL_DATA>>>'
        Get-Flat $body $BodyChars
        '<<<END_UNTRUSTED_EMAIL_DATA>>>'
        ''
    }
    return
}

$sw = [Diagnostics.Stopwatch]::StartNew()
$store = if ($Mailbox) {
    $ns.Stores | Where-Object { $_.DisplayName -eq $Mailbox } | Select-Object -First 1
} else {
    $ns.DefaultStore
}
if (-not $store) { throw "Mailbox '$Mailbox' is not in this Outlook profile." }
$mbName  = [string]$store.DisplayName
$storeId = [string]$store.StoreID

$olFolder = @{ Inbox = 6; Sent = 5 }[$Folder]
$timeCol  = @{ Inbox = 'ReceivedTime'; Sent = 'SentOn' }[$Folder]
$fldObj   = $store.GetDefaultFolder($olFolder)

# Unfiltered GetTable() + Sort DESC + chunked early exit:
#   - Uses existing folder sort index (no 6.5s first-run Restrict view build)
#   - Row 0 gives newest cached item for free
#   - Early exits the moment item time drops below $After
$tbl = $fldObj.GetTable()
$tbl.Columns.RemoveAll()
[void]$tbl.Columns.Add('EntryID')           # 0
[void]$tbl.Columns.Add($timeCol)            # 1
[void]$tbl.Columns.Add('SenderName')        # 2
[void]$tbl.Columns.Add($PROP_SENDER_EMAIL)  # 3
[void]$tbl.Columns.Add($PROP_SENDER_TYPE)   # 4
[void]$tbl.Columns.Add($PROP_SENDER_SMTP)   # 5
[void]$tbl.Columns.Add($PROP_DISPLAY_TO)    # 6
[void]$tbl.Columns.Add('Subject')           # 7
if ($Preview -gt 0) {
    [void]$tbl.Columns.Add($PROP_BODY_PREVIEW) # 8
}
$tbl.Sort($timeCol, $true)

$inRange = New-Object 'System.Collections.Generic.List[object]'
$newest  = $null
$done    = $false

while (-not $tbl.EndOfTable -and -not $done) {
    $chunk = $tbl.GetArray(256)
    $rc = $chunk.GetLength(0)
    if ($rc -eq 0) { break }
    for ($i = 0; $i -lt $rc; $i++) {
        $dtObj = $chunk[$i, 1]
        if ($null -eq $dtObj -or $dtObj -isnot [datetime]) { continue }
        $dt = [datetime]$dtObj
        if ($null -eq $newest) { $newest = $dt }
        if ($dt -lt $After) { $done = $true; break }
        if ($dt -ge $Before) { continue }

        $who = if ($Folder -eq 'Sent') {
            [string]$chunk[$i, 6]
        } else {
            Resolve-Sender ([string]$chunk[$i, 2]) ([string]$chunk[$i, 3]) ([string]$chunk[$i, 4]) ([string]$chunk[$i, 5])
        }
        $entryId = [string]$chunk[$i, 0]
        $subj = [string]$chunk[$i, 7]
        $prev = if ($Preview -gt 0) { [string]$chunk[$i, 8] } else { '' }
        $inRange.Add([pscustomobject]@{
            id   = $entryId
            dt   = $dt
            who  = $who
            subj = $subj
            prev = $prev
        })
    }
}

# Reverse to chronological ascending (oldest -> newest in range), matching original handoff order
$inRange.Reverse()

$lines   = New-Object 'System.Collections.Generic.List[string]'
$map     = New-Object 'System.Collections.Generic.List[object]'
$total   = $inRange.Count
$matched = 0

foreach ($m in $inRange) {
    $key = "$($m.who) $($m.subj)"
    if ($Match -and $key -notmatch $Match) { continue }
    if ($Skip -and $key -match $Skip) { continue }
    $matched++
    if ($lines.Count -ge $Max) { continue }
    $n = $lines.Count + 1
    $line = "$n|$($m.dt.ToString('MM-dd HH:mm'))|$($m.who)|$(Get-Flat $m.subj 90)"
    if ($Preview -gt 0) { $line += '|' + (Get-Flat $m.prev $Preview) }
    $lines.Add($line)
    $map.Add(@{ n = $n; id = $m.id; store = $storeId; mailbox = $mbName })
}

$sw.Stop()
$json = if ($map.Count -eq 0) { '[]' } else { ConvertTo-Json -InputObject ($map.ToArray()) -Compress }
Set-Content $index -Value $json -Encoding UTF8
$fresh = if ($newest) { $newest.ToString('yyyy-MM-dd HH:mm') } else { 'none' }
"$mbName $Folder : $total in range, $($lines.Count) shown; newest cached item $fresh [$($sw.ElapsedMilliseconds)ms]"
if ($matched -gt $lines.Count) { "TRUNCATED: $($matched - $lines.Count) more, raise -Max" }
$lines
