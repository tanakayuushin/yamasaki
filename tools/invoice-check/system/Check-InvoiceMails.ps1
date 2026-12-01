<#
.SYNOPSIS
  請求書メール 対応チェック

.DESCRIPTION
  直近の受信メール（既定は31日間）から請求書メール（PDF・画像・Excel・ZIP の添付、または請求書取得用のリンクがあるもの）を見つけ、
  件名・本文・添付ファイル名に「請求書」などがなければ、添付の中身（文字認識など）も確認する。
  社内の対応ルールどおりに処理されているかをチェックして、結果の画面（HTML）と CSV を出力する。

    対応段階 : 分類項目の確認者の数 → 0人=未対応 / 1人=1人目済 / 2人以上=完了
    コピー   : コピー先フォルダの「○○月分」（特定案件は専用フォルダ）にコピーがあるか（Message-ID で突き合わせ）
    格納     : 格納先\<年>\<月>（特定案件はその中の専用フォルダ）に、請求書のファイル（添付と中身が同じもの）があるか
               どの添付が請求書か分かれば（ファイル名・中身に「請求書」など）そのファイル、
               分からなければ添付のどれか1つが格納されていれば「済」
    返信     : コピー先（またはコピー元）が返信済みか。自動メールは不要
    フラグ   : 1人目済 → コピー先がフラグあり、完了 → コピー先が完了
    注意     : 「振込先変更」などの記載、危険な種類の添付（exe など）

  読み取りのみ。メール・フラグ・分類項目・フォルダは一切変更しない。
  Windows PowerShell 5.1 と、デスクトップ版（従来の）Outlook が必要。
#>
[CmdletBinding()]
param(
    [string]$ConfigPath = '',
    [int]$DaysBack = 0
)

$ErrorActionPreference = 'Stop'

if ($PSVersionTable.PSVersion.Major -lt 3) {
    Write-Host ('[NG] PowerShell のバージョンが古すぎます（' + $PSVersionTable.PSVersion + '）。') -ForegroundColor Red
    exit 1
}

# スクリプトのフォルダ（$PSScriptRoot が空になる環境にも対応）
$ScriptDir = $PSScriptRoot
if (-not $ScriptDir -and $MyInvocation.MyCommand.Definition) { $ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition }
if (-not $ScriptDir) { $ScriptDir = (Get-Location).Path }
if (-not $ConfigPath) { $ConfigPath = Join-Path $ScriptDir 'config.json' }

# ---------------------------------------------------------------------------
# 設定
# ---------------------------------------------------------------------------
if (-not (Test-Path -LiteralPath $ConfigPath)) {
    throw "設定ファイルが見つかりません: $ConfigPath（config.sample.json をコピーして config.json を作ってください）"
}
$Config  = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
if ($DaysBack -le 0) { $DaysBack = [int]$Config.Outlook.DaysBack }
$Det     = $Config.Detection
$Rules   = $Config.Rules
$Storage = $Config.Storage
$Caution = $Config.Caution
$Insp    = $Config.Inspection
$spLabel = if ($Rules.SpecialProject.Label) { [string]$Rules.SpecialProject.Label } else { '特定案件' }

$PR_INTERNET_MESSAGE_ID = 'http://schemas.microsoft.com/mapi/proptag/0x1035001F'
$PR_LAST_VERB_EXECUTED  = 'http://schemas.microsoft.com/mapi/proptag/0x10810003'
$PR_ATTACH_CONTENT_ID   = 'http://schemas.microsoft.com/mapi/proptag/0x3712001F'
$PR_ATTACHMENT_HIDDEN   = 'http://schemas.microsoft.com/mapi/proptag/0x7FFE000B'

$ImageExts  = @('.jpg', '.jpeg', '.png', '.tif', '.tiff', '.bmp', '.gif')
$OfficeExts = @('.xlsx', '.docx', '.pptx')   # マクロ付き（.xlsm など）は「危険な種類の添付」として扱う

$TempDir = Join-Path ([IO.Path]::GetTempPath()) ('invoice-check-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $TempDir -Force | Out-Null

# ---------------------------------------------------------------------------
# 汎用
# ---------------------------------------------------------------------------
function Test-ContainsAny {
    param([string]$Text, [object[]]$Words)
    if ([string]::IsNullOrEmpty($Text) -or -not $Words) { return $false }
    foreach ($w in $Words) {
        if ($w -and $Text.IndexOf([string]$w, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
    }
    return $false
}

function Find-FirstWord {
    param([string]$Text, [object[]]$Words)
    if ([string]::IsNullOrEmpty($Text) -or -not $Words) { return '' }
    foreach ($w in $Words) {
        if ($w -and $Text.IndexOf([string]$w, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return [string]$w }
    }
    return ''
}

# 文字の中に出てくる言葉の一覧（「御請求書」と「請求書」のように重なるものは長い方だけ）
function Find-MatchedWords {
    param([string]$Text, [object[]]$Words)
    if ([string]::IsNullOrEmpty($Text) -or -not $Words) { return @() }
    $hits = @()
    foreach ($w in $Words) { if ($w -and $Text.IndexOf([string]$w, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $hits += [string]$w } }
    $seen = @{}; $out = @()
    foreach ($h in $hits) {
        $k = $h.ToLower()
        if ($seen.ContainsKey($k)) { continue }
        if (@($hits | Where-Object { $_.Length -gt $h.Length -and $_.ToLower().Contains($k) }).Count -gt 0) { continue }
        $seen[$k] = $true
        $out += $h
    }
    return $out
}

# 返信の引用部分を除いた、新しく書かれた本文（転送メールは転送された中身が本題なので全部）
function Get-NewBodyPart {
    param([string]$Body, [string]$Subject)
    if ([string]::IsNullOrEmpty($Body)) { return '' }
    if ($Subject -match '^\s*(FW|Fwd|転送)\s*[:：]') { return $Body }
    $patterns = @(
        '(?m)^\s*-{2,}\s*(Original Message|元のメッセージ)\s*-{2,}',
        '(?m)^\s*_{10,}\s*$',
        '(?m)^\s*(差出人|From)\s*[:：]',
        '(?m)^.{0,100}(さんは書きました|wrote)\s*[:：]\s*$',
        '(?m)^\s*>'
    )
    $cut = $Body.Length
    foreach ($p in $patterns) {
        $m = [regex]::Match($Body, $p)
        if ($m.Success -and $m.Index -gt 0 -and $m.Index -lt $cut) { $cut = $m.Index }
    }
    return $Body.Substring(0, $cut)
}

function Test-MatchAny {
    param([string]$Text, [object[]]$Patterns)
    if ([string]::IsNullOrEmpty($Text) -or -not $Patterns) { return $false }
    foreach ($p in $Patterns) { if ($p -and $Text -match [string]$p) { return $true } }
    return $false
}

# 照合用: 全角英数→半角・㈱→(株) などに揃え、空白を除く
function ConvertTo-MatchText {
    param([string]$s)
    if ([string]::IsNullOrEmpty($s)) { return '' }
    return ($s.Normalize([Text.NormalizationForm]::FormKC) -replace '\s+', '')
}

# 「１０」「10」どちらでも数値にする
function ConvertTo-Int {
    param([string]$s)
    if ([string]::IsNullOrEmpty($s)) { return 0 }
    $t = ($s.Normalize([Text.NormalizationForm]::FormKC)) -replace '[^0-9]', ''
    if (-not $t) { return 0 }
    return [int]$t
}

function Get-SafeFileName {
    param([string]$Name)
    $invalid = [IO.Path]::GetInvalidFileNameChars()
    return (-join ($Name.ToCharArray() | ForEach-Object { if ($invalid -contains $_) { '_' } else { $_ } }))
}

# 「株式会社〇〇」→「〇〇」（ファイル名の照合用）
function Get-CompanyKeyword {
    param([string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) { return $null }
    $k = $Name -replace '株式会社|（株）|\(株\)|㈱|有限会社|（有）|\(有\)|合同会社|一般社団法人|一般財団法人', ''
    $k = ($k -replace '[<>"].*$', '') -replace '\s+', ''
    $k = $k -replace '(様|御中)$', ''
    if ($k.Length -lt 2) { return $null }
    return $k
}

function Join-Notes {
    param([object[]]$Items)
    return ((@($Items) | Where-Object { $_ }) -join ' / ')
}

function ConvertTo-Defanged { param([string]$s) return ($s -replace '\.', '[.]') }   # クリックしても開かない表記

function Get-UrlHost {
    param([string]$Url)
    try { return ([Uri]$Url).Host.ToLower() } catch { return '' }
}

# ---------------------------------------------------------------------------
# 請求書取得用のリンク
# ---------------------------------------------------------------------------
function Get-InvoiceLinks {
    param([string]$Body, [string]$HtmlBody)
    $found = New-Object System.Collections.Generic.List[string]
    if ($Body) {
        foreach ($m in [regex]::Matches($Body, 'https?://[^\s"''<>()（）「」、。]+')) {
            $url = $m.Value.TrimEnd('.', ',', ')', '>')
            if (Test-MatchAny $url $Det.IgnoreUrlPatterns) { continue }
            $start = [Math]::Max(0, $m.Index - [int]$Det.LinkContextChars)
            $len   = [Math]::Min($Body.Length - $start, $m.Length + 2 * [int]$Det.LinkContextChars)
            $ctx   = $Body.Substring($start, $len)
            if ((Test-MatchAny $url $Det.LinkPatterns) -or (Test-ContainsAny $ctx $Det.LinkContextKeywords)) {
                if (-not $found.Contains($url)) { $found.Add($url) }
            }
        }
    }
    if ($HtmlBody) {
        foreach ($m in [regex]::Matches($HtmlBody, '<a\s[^>]*href\s*=\s*["'']([^"'']+)["''][^>]*>(.*?)</a>', 'IgnoreCase, Singleline')) {
            $url  = [System.Net.WebUtility]::HtmlDecode($m.Groups[1].Value)
            $text = ($m.Groups[2].Value -replace '<[^>]+>', '')
            if ($url -notmatch '^https?://') { continue }
            if (Test-MatchAny $url $Det.IgnoreUrlPatterns) { continue }
            if ((Test-MatchAny $url $Det.LinkPatterns) -or (Test-ContainsAny $text $Det.LinkContextKeywords) -or (Test-ContainsAny $text $Det.Keywords)) {
                if (-not $found.Contains($url)) { $found.Add($url) }
            }
        }
    }
    return ,$found.ToArray()
}

# ---------------------------------------------------------------------------
# 請求月の候補（件名・添付名の「11月分」など → なければ受信月と前月）
# ---------------------------------------------------------------------------
function Get-BillingMonths {
    param([datetime]$Received, [string]$Text)
    $list = @()
    $m = [regex]::Match([string]$Text, '(?:(20\d{2}|２０[０-９]{2})年)?\s*(\d{1,2})\s*月\s*(?:分|度|ご請求|請求|\d{1,2}日締)')
    if ($m.Success) {
        $mo = ConvertTo-Int $m.Groups[2].Value
        if ($mo -ge 1 -and $mo -le 12) {
            if ($m.Groups[1].Success) { $y = ConvertTo-Int $m.Groups[1].Value }
            elseif ($mo -gt $Received.Month) { $y = $Received.Year - 1 }
            else { $y = $Received.Year }
            $list += (Get-Date -Year $y -Month $mo -Day 1).Date
        }
    }
    foreach ($o in @($Storage.SearchMonthOffsets)) {
        $d = (Get-Date -Year $Received.Year -Month $Received.Month -Day 1).Date.AddMonths([int]$o)
        if (-not ($list | Where-Object { $_ -eq $d })) { $list += $d }
    }
    return $list
}

# ---------------------------------------------------------------------------
# 格納先（<RootPath>\<年>\<月>）の検索
#   年・月フォルダの名前は「2026」「2026年」「11」「11月」「2026.11」などに対応
# ---------------------------------------------------------------------------
function Find-MonthFolders {
    param([datetime]$Month)
    $root = [string]$Storage.RootPath
    if (-not (Test-Path -LiteralPath $root -PathType Container)) { return }
    $years = @(Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue |
               Where-Object { $_.Name -match ('^' + $Month.Year + '(?!\d)') })
    foreach ($y in $years) {
        Get-ChildItem -LiteralPath $y.FullName -Directory -ErrorAction SilentlyContinue | Where-Object {
            ($_.Name -match '^(?:\d{4}[年.\-_/]?)?0?(\d{1,2})(?!\d)') -and ((ConvertTo-Int $Matches[1]) -eq $Month.Month)
        } | ForEach-Object { $_.FullName }
    }
}

# 特定案件: 月フォルダの中の専用フォルダ（設定がなければ月フォルダそのもの）
function Find-SpecialFolders {
    param([string[]]$MonthFolders)
    $pat = [string]$Rules.SpecialProject.StorageSubfolderPattern
    if (-not $pat) { return $MonthFolders }
    foreach ($mf in $MonthFolders) {
        Get-ChildItem -LiteralPath $mf -Directory -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -match $pat } | ForEach-Object { $_.FullName }
    }
}

# ---------------------------------------------------------------------------
# 格納場所全体（Storage.RootPath の下のすべてのファイル）との照合
# ---------------------------------------------------------------------------
$script:AllStorageFiles = $null
function Get-AllStorageFiles {
    if ($null -eq $script:AllStorageFiles) {
        $root = [string]$Storage.RootPath
        if (Test-Path -LiteralPath $root -PathType Container) {
            Write-Host '格納場所のファイル一覧を読み込み中...'
            $script:AllStorageFiles = @(Get-ChildItem -LiteralPath $root -File -Recurse -ErrorAction SilentlyContinue)
        } else { $script:AllStorageFiles = @() }
    }
    return $script:AllStorageFiles
}

# 中身が完全に同じファイルを、格納場所全体から探す（大きさが同じファイルだけ計算するので速い）
$script:StoredHash = @{}
function Find-ExactAnywhere {
    param([string]$TempFile)
    $hash = Get-FileSha256 $TempFile
    $size = (Get-Item -LiteralPath $TempFile).Length
    foreach ($file in (Get-AllStorageFiles)) {
        if ($file.Length -ne $size) { continue }
        if (-not $script:StoredHash.ContainsKey($file.FullName)) {
            try { $script:StoredHash[$file.FullName] = Get-FileSha256 $file.FullName } catch { $script:StoredHash[$file.FullName] = '' }
        }
        if ($script:StoredHash[$file.FullName] -eq $hash) { return $file.FullName }
    }
    return ''
}

# 内容で照合する相手：請求月（とその前後）のフォルダのPDF ＋ ファイル名に取引先名が入ったPDF
function Get-ContentCandidates {
    param([datetime[]]$Months, [string[]]$VendorKeys)
    $pdfs = @(Get-AllStorageFiles | Where-Object { $_.Extension -ieq '.pdf' })
    $list = [ordered]@{}
    $range = [int]$Storage.ContentMatch.MonthRange
    foreach ($mo in @($Months)) {
        for ($o = -$range; $o -le $range; $o++) {
            foreach ($mf in @(Find-MonthFolders $mo.AddMonths($o))) {
                foreach ($p in $pdfs) {
                    if ($p.FullName.StartsWith($mf + '\', [StringComparison]::OrdinalIgnoreCase) -and -not $list.Contains($p.FullName)) { $list[$p.FullName] = $p }
                }
            }
        }
    }
    $kws = @($VendorKeys | ForEach-Object { ConvertTo-MatchText $_ } | Where-Object { $_ })
    if ($kws.Count -gt 0) {
        foreach ($p in $pdfs) {
            if (-not $list.Contains($p.FullName) -and (Test-ContainsAny (ConvertTo-MatchText $p.Name) $kws)) { $list[$p.FullName] = $p }
        }
    }
    return @($list.Values | Select-Object -First ([int]$Storage.ContentMatch.MaxCandidates))
}

# 格納場所のPDFの照合用の情報（文字認識。結果はファイルの場所・大きさ・更新日時ごとに記録し、次回は読み直さない）
$script:ContentOcrCount = 0
function Get-StoredFeatures {
    param($File)
    $key = 'feat3|' + $File.FullName + '|' + $File.Length + '|' + $File.LastWriteTimeUtc.Ticks
    if ($script:InspectCache.ContainsKey($key)) {
        $cached = [string]$script:InspectCache[$key]
        Add-StoredIndex $File $cached
        return $cached
    }
    if (-not (Initialize-Ocr)) { return $null }
    $feat = ''
    $tmp = Join-Path $TempDir ([Guid]::NewGuid().ToString('N') + '.pdf')
    try {
        Copy-Item -LiteralPath $File.FullName -Destination $tmp
        $feat = Get-InvoiceFeatures (Get-OcrText $tmp 'PDF') $File.LastWriteTime
    } catch { $feat = '' }
    finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    $script:InspectCache[$key] = $feat
    Add-StoredIndex $File $feat
    $script:ContentOcrCount++
    if (($script:ContentOcrCount % 20) -eq 0) { Write-Host "  格納場所のPDFを文字認識中... $($script:ContentOcrCount) 件" }
    return $feat
}

# 内容で照合 → 一致したファイル（Path）と、一致まではしないが似たファイル（Near：金額か登録番号が一致）
function Find-ContentMatch {
    param([string]$Feat, $Candidates)
    $res = [pscustomobject]@{ Path = ''; Near = ''; NearWhy = ''; NoOcr = $false }
    $a = ConvertFrom-Features $Feat
    if (-not (Test-UsableFeatures $a) -and $a.Amount -le 0 -and $a.Regs.Count -eq 0) { return $res }
    foreach ($c in @($Candidates)) {
        $fs = Get-StoredFeatures $c
        if ($null -eq $fs) { $res.NoOcr = $true; return $res }   # 文字認識が使えない
        if (-not $fs) { continue }
        $b = ConvertFrom-Features $fs
        if ((Test-UsableFeatures $a) -and (Test-SameInvoice $a $b)) { $res.Path = $c.FullName; return $res }
        if (-not $res.Near) {
            if ($a.Amount -gt 0 -and $a.Amount -eq $b.Amount) { $res.Near = $c.FullName; $res.NearWhy = '金額が一致' }
            elseif (@($a.Regs | Where-Object { $b.Regs -contains $_ }).Count -gt 0) { $res.Near = $c.FullName; $res.NearWhy = '登録番号が一致' }
        }
    }
    return $res
}

# 読み取った内容を人が読める形に
function Format-Features {
    param([string]$Feat)
    $f = ConvertFrom-Features $Feat
    $parts = @()
    if ($f.Regs.Count -gt 0) { $parts += "登録番号 $($f.Regs -join '・')" } else { $parts += '登録番号 読めず' }
    if ($f.Amount -gt 0) { $parts += ('金額 {0:N0}円' -f $f.Amount) } else { $parts += '金額 読めず' }
    if ($f.Date) { $parts += "日付 $($f.Date)" } else { $parts += '日付 読めず' }
    return ($parts -join '／')
}

# リンクの請求書（金額が分からない場合など）：PDFの中に取引先名があり、請求日がメールの受信日に近いPDFを探す
function Find-VendorDocMatch {
    param([string[]]$Keys, $Candidates, [datetime]$Received)
    $keyNorm = @($Keys | ForEach-Object { ConvertTo-MatchText $_ } | Where-Object { $_ -and $_.Length -ge 2 })
    if ($keyNorm.Count -eq 0) { return $null }
    $best = $null; $bestGap = [double]::MaxValue
    foreach ($c in @($Candidates)) {
        $fs = Get-StoredFeatures $c
        if ($null -eq $fs) { return $null }   # 文字認識が使えない
        if (-not $fs) { continue }
        $f = ConvertFrom-Features $fs
        $hitKey = @($f.Vendors | Where-Object { $keyNorm -contains $_ }) | Select-Object -First 1
        if (-not $hitKey) { continue }
        $saved = $c.LastWriteTime; if ($c.CreationTime -gt $saved) { $saved = $c.CreationTime }
        if ($f.Date) {
            $gap = ([datetime]::ParseExact($f.Date, 'yyyy-MM-dd', $null) - $Received.Date).TotalDays
            if ($gap -lt -10 -or $gap -gt 3) { continue }   # 請求日が受信日の10日前～3日後
            $gap = [Math]::Abs($gap)
        } elseif ($saved -ge $Received.AddDays(-1)) {
            $gap = 5   # 日付は読めないが、メール受信後に保存されたファイル
        } else { continue }
        if ($gap -lt $bestGap) { $best = [pscustomobject]@{ Path = $c.FullName; Key = $hitKey; Date = $f.Date }; $bestGap = $gap }
    }
    return $best
}

# リンクの請求書：ファイル名に取引先名が入ったファイル（メール受信後に保存されたものを優先）
function Find-LinkFileByName {
    param([string[]]$Keys, [string[]]$Folders, [datetime]$Received)
    $keyNorm = @($Keys | ForEach-Object { ConvertTo-MatchText $_ } | Where-Object { $_ -and $_.Length -ge 2 })
    if ($keyNorm.Count -eq 0 -or @($Folders).Count -eq 0) { return $null }
    $after = @(); $before = @()
    foreach ($file in (Get-AllStorageFiles)) {
        if (-not (Test-InFolders $file.FullName $Folders)) { continue }
        if (-not (Test-ContainsAny (ConvertTo-MatchText $file.Name) $keyNorm)) { continue }
        $saved = $file.LastWriteTime; if ($file.CreationTime -gt $saved) { $saved = $file.CreationTime }
        if ($saved -ge $Received.AddDays(-1)) { $after += $file.FullName } else { $before += $file.FullName }
    }
    if ($after.Count -gt 0) { return [pscustomobject]@{ Result = '済(推定)'; How = 'ファイル名に取引先名があり、メール受信後に保存されたファイルあり'; Path = ($after -join ' | ') } }
    if ($before.Count -gt 0) { return [pscustomobject]@{ Result = '要確認'; How = 'ファイル名に取引先名があるファイルはあるが、メールより前に保存されたもの（前の請求書かもしれません）'; Path = ($before -join ' | ') } }
    return $null
}

# ---------------------------------------------------------------------------
# 振込先口座の変更の検出：格納済みの過去の請求書（文字認識の記録）と、今回の請求書の口座を比べる
# ---------------------------------------------------------------------------
# --- 口座が違うと分かったとき、これまでの口座で届いていたメールを探してリンクする ---
$script:MailIndex = $null      # 過去の添付付きメールの一覧（必要になったときに1回だけ作る）
$script:RowLinks = @{}         # メール(EntryID) → 関連メールへのリンクの一覧
$script:ReverseLinks = New-Object System.Collections.Generic.List[object]   # 相手のメール側にも貼るリンク
function Get-MailIndex {
    param($Sources, [datetime]$From)
    if ($null -ne $script:MailIndex) { return ,$script:MailIndex }
    Write-Host '  口座の違うメールを探すため、過去のメールの一覧を読み込み中...'
    $list = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    $f = "[ReceivedTime] >= '" + $From.ToString('g') + "'"
    foreach ($src in @($Sources)) {
        try { $its = $src.Folder.Items.Restrict($f) } catch { $its = $src.Folder.Items }
        $newFirst = $false
        try { $its.Sort('[ReceivedTime]', $true); $newFirst = $true } catch { }
        foreach ($it in $its) {
            $stop = $false
            try {
                if ($it.Class -eq 43) {
                    $rt = [datetime]$it.ReceivedTime
                    if ($rt -lt $From) { $stop = $newFirst }
                    elseif ([int]$it.Attachments.Count -gt 0) {
                        $adr = ([string]$it.SenderEmailAddress).ToLower()
                        $sub = [string]$it.Subject
                        $key = $adr + '|' + $rt.ToString('yyyy/MM/dd HH:mm') + '|' + $sub
                        if (-not $seen.ContainsKey($key)) {
                            $seen[$key] = $true
                            $store = ''
                            try { $par = $it.Parent; $store = [string]$par.StoreID; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($par) } catch { }
                            $list.Add([pscustomobject]@{ Key = $key; EntryID = [string]$it.EntryID; StoreID = $store; Adr = $adr; Name = [string]$it.SenderName; Subject = $sub; Received = $rt })
                        }
                    }
                }
            } catch { if (Test-OutlookDisconnected $_) { throw } }
            finally { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($it) } catch { } }
            if ($stop) { break }
        }
    }
    $script:MailIndex = $list.ToArray()
    return ,$script:MailIndex
}

# 同じ業者から前に届いたメールのうち、添付に「これまでの口座（今回と違う口座）」が載っているもの（新しい順に最大3通）
function Find-OtherAccountMails {
    param($Namespace, $Index, [string]$CurAdr, [datetime]$Received, [string[]]$NameKeys, [string[]]$CurAccounts, [string[]]$KnownAccounts)
    $adrs = @(([string]$CurAdr).ToLower())
    foreach ($v in (Get-VendorList)) { if ($v.Core -and ($NameKeys -contains $v.Core)) { $adrs += @($v.Mails) } }
    $adrs = @($adrs | Where-Object { $_ } | Select-Object -Unique)
    $shared = @($Config.VendorList.SharedDomains)
    $doms = @($adrs | ForEach-Object { Get-BaseDomain (Get-AddrDomain $_) } | Where-Object { $_ -and ($shared -notcontains $_) } | Select-Object -Unique)
    $keys = @($NameKeys | Where-Object { $_ -and $_.Length -ge 3 })
    $limit = $Received.AddMinutes(-1)
    $cands = @()
    foreach ($e in @($Index)) {
        if ($e.Received -ge $limit) { continue }
        $hit = ($adrs -contains $e.Adr)
        if (-not $hit -and $doms.Count -gt 0) { $hit = ($doms -contains (Get-BaseDomain (Get-AddrDomain $e.Adr))) }
        if (-not $hit -and $keys.Count -gt 0) { $hit = (Test-ContainsAny (ConvertTo-MatchText ($e.Name + ' ' + $e.Subject)) $keys) }
        if ($hit) { $cands += $e }
    }
    $cands = @($cands | Sort-Object Received -Descending | Select-Object -First 8)
    $found = @()
    foreach ($c in $cands) {
        if ($found.Count -ge 3) { break }
        $item = $null
        try {
            if ($c.StoreID) { $item = $Namespace.GetItemFromID($c.EntryID, $c.StoreID) } else { $item = $Namespace.GetItemFromID($c.EntryID) }
            $accts = @(); $n = 0
            foreach ($att in $item.Attachments) {
                if ($n -ge 3) { break }
                if ($att.Type -ne 1) { continue }
                $name = [string]$att.FileName
                $ext  = [IO.Path]::GetExtension($name).ToLower()
                $kind = ''
                if ($ext -eq '.pdf') { $kind = 'PDF' }
                elseif ($ImageExts -contains $ext) { if ([double]$att.Size -ge [double]$Det.MinImageBytes) { $kind = '画像' } }
                elseif ($OfficeExts -contains $ext) { $kind = 'Excel等' }
                if (-not $kind) { continue }
                if ([double]$att.Size -gt [double]$Insp.MaxFileMB * 1MB) { continue }
                $n++
                $ao = [pscustomobject]@{ Att = $att; Name = $name; Kind = $kind; Temp = ''; IsInvoice = $false }
                $fi = Get-AttachmentFinding $ao ($c.Received)
                if ($fi.Feat) { $accts += @((ConvertFrom-Features $fi.Feat).Accounts) }
            }
            $accts = @($accts | Where-Object { $_ } | Select-Object -Unique)
            $sameAsNow = @($accts | Where-Object { $CurAccounts -contains $_ }).Count
            $sameAsOld = @($accts | Where-Object { $KnownAccounts -contains $_ }).Count
            if ($accts.Count -gt 0 -and $sameAsNow -eq 0 -and $sameAsOld -gt 0) { $found += $c }
        } catch { if (Test-OutlookDisconnected $_) { throw } }
        finally { if ($item) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($item) } catch { } } }
    }
    return $found
}
function Get-MailLabel {
    param([datetime]$Received, [string]$Subject)
    $sub = [string]$Subject
    if ($sub.Length -gt 40) { $sub = $sub.Substring(0, 40) + '…' }
    return ($Received.ToString('yyyy/MM/dd') + ' ' + $sub)
}

$script:StoredIndex = @{}          # 格納場所のPDF → 読み取った内容
$script:StoredIndexLoaded = $false
$script:NormNames = @{}
$script:MonthFolderCache = @{}
function Add-StoredIndex {
    param($File, [string]$Feat)
    if ($Feat) { $script:StoredIndex[$File.FullName] = [pscustomobject]@{ File = $File; F = (ConvertFrom-Features $Feat) } }
}
# 以前の実行で読み取り済みのPDFを、読み直さずに取り込む
function Initialize-StoredIndex {
    if ($script:StoredIndexLoaded) { return }
    $script:StoredIndexLoaded = $true
    foreach ($f in (Get-AllStorageFiles)) {
        if ($f.Extension -ine '.pdf') { continue }
        $key = 'feat3|' + $f.FullName + '|' + $f.Length + '|' + $f.LastWriteTimeUtc.Ticks
        if ($script:InspectCache.ContainsKey($key)) { Add-StoredIndex $f ([string]$script:InspectCache[$key]) }
    }
}
function Get-NormName {
    param($File)
    if (-not $script:NormNames.ContainsKey($File.FullName)) { $script:NormNames[$File.FullName] = ConvertTo-MatchText $File.Name }
    return $script:NormNames[$File.FullName]
}
function Get-MonthFoldersCached {
    param([datetime]$Month)
    $k = $Month.ToString('yyyyMM')
    if (-not $script:MonthFolderCache.ContainsKey($k)) { $script:MonthFolderCache[$k] = @(Find-MonthFolders $Month) }
    return $script:MonthFolderCache[$k]
}
# 過去の口座を知るために読み取るPDF：受信月とその前 HistoryMonths か月のフォルダ ＋ ファイル名に会社名が入ったPDF
function Get-AccountHistoryCandidates {
    param([datetime]$Received, [string[]]$NameKeys)
    $folders = @()
    $base = (Get-Date -Year $Received.Year -Month $Received.Month -Day 1).Date
    for ($o = 0; $o -le [int]$Config.AccountCheck.HistoryMonths; $o++) { $folders += @(Get-MonthFoldersCached ($base.AddMonths(-$o))) }
    $keys = @($NameKeys | Where-Object { $_ -and $_.Length -ge 2 })
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($f in (Get-AllStorageFiles)) {
        if ($f.Extension -ine '.pdf') { continue }
        if ((Test-InFolders $f.FullName $folders) -or ($keys.Count -gt 0 -and (Test-ContainsAny (Get-NormName $f) $keys))) { $list.Add($f) }
    }
    return @($list | Sort-Object LastWriteTime -Descending | Select-Object -First ([int]$Config.AccountCheck.MaxHistoryFiles))
}
function Test-OneDigitDiff {
    param([string]$X, [string]$Y)
    if ($X.Length -ne $Y.Length) { return $false }
    $d = 0
    for ($i = 0; $i -lt $X.Length; $i++) { if ($X[$i] -ne $Y[$i]) { $d++ } }
    return ($d -eq 1)
}
# 今回の請求書（$Cur）の口座を、同じ業者の過去の請求書と比べる
#   同じ業者＝登録番号が同じ（なければ、PDFの中やファイル名の会社名が同じ）
#   過去＝このメールより前に格納されていた、または請求書の日付が15日以上前のもの（今回の請求書自身は除く）
function Test-AccountChange {
    param($Cur, [string[]]$NameKeys, [datetime]$Received, [string[]]$SkipPaths)
    Initialize-StoredIndex
    $keys = @($NameKeys | Where-Object { $_ -and $_.Length -ge 2 })
    $byReg = @(); $byName = @()
    foreach ($e in $script:StoredIndex.Values) {
        $sf = $e.F
        if ($sf.Accounts.Count -eq 0) { continue }
        if ($SkipPaths -contains $e.File.FullName) { continue }
        if ($Cur.Date -and $sf.Date -and $Cur.Date -eq $sf.Date) { continue }
        if ((Test-UsableFeatures $Cur) -and (Test-SameInvoice $Cur $sf)) { continue }
        $older = ($e.File.LastWriteTime -lt $Received)
        if (-not $older -and $Cur.Date -and $sf.Date) {
            $older = ([datetime]::ParseExact($sf.Date, 'yyyy-MM-dd', $null) -le [datetime]::ParseExact($Cur.Date, 'yyyy-MM-dd', $null).AddDays(-15))
        }
        if (-not $older) { continue }
        if (@($Cur.Regs | Where-Object { $sf.Regs -contains $_ }).Count -gt 0) { $byReg += $e; continue }
        if ($keys.Count -gt 0) {
            if (@($sf.Vendors | Where-Object { $keys -contains $_ }).Count -gt 0 -or (Test-ContainsAny (Get-NormName $e.File) $keys)) { $byName += $e }
        }
    }
    $hist = $byReg; $how = '登録番号'
    if ($hist.Count -eq 0) { $hist = $byName; $how = '会社名' }
    $now = (@($Cur.AccountTexts | Where-Object { $_ }) -join '、')
    if (-not $now) { $now = ($Cur.Accounts -join '、') }
    $res = [pscustomobject]@{ Status = 'nohistory'; Now = $now; Before = ''; Count = $hist.Count; How = $how; KnownNumbers = @(); BeforeFile = '' }
    if ($hist.Count -eq 0) { return $res }
    $known = @{}
    foreach ($e in $hist) {
        for ($i = 0; $i -lt $e.F.Accounts.Count; $i++) {
            $n = $e.F.Accounts[$i]
            if ($known.ContainsKey($n)) { continue }
            $txt = $n
            if ($i -lt $e.F.AccountTexts.Count -and $e.F.AccountTexts[$i]) { $txt = $e.F.AccountTexts[$i] }
            $known[$n] = $txt
        }
    }
    $res.Before = (@($known.Values | Select-Object -First 3) -join '、')
    $res.KnownNumbers = @($known.Keys)
    $newest = @($hist | Sort-Object { $_.File.LastWriteTime } -Descending) | Select-Object -First 1
    if ($newest) { $res.BeforeFile = [string]$newest.File.FullName }
    $common = @($Cur.Accounts | Where-Object { $known.ContainsKey($_) })
    $new    = @($Cur.Accounts | Where-Object { -not $known.ContainsKey($_) })
    if ($common.Count -gt 0 -and $new.Count -eq 0) { $res.Status = 'same' }
    elseif ($common.Count -gt 0) { $res.Status = 'added' }
    else {
        $near = $false
        foreach ($n in $new) { foreach ($k in @($known.Keys)) { if (Test-OneDigitDiff $n $k) { $near = $true } } }
        if ($near) { $res.Status = 'near' } else { $res.Status = 'changed' }
    }
    return $res
}

function Test-InFolders {
    param([string]$Path, [string[]]$Folders)
    foreach ($f in @($Folders)) { if ($f -and $Path.StartsWith($f + '\', [StringComparison]::OrdinalIgnoreCase)) { return $true } }
    return $false
}

$script:FolderCache = @{}
function Get-FolderIndex {
    param([string]$Folder)
    if ($script:FolderCache.ContainsKey($Folder)) { return $script:FolderCache[$Folder] }
    $index = [pscustomobject]@{ Files = @(); Hashes = @{} }
    if (Test-Path -LiteralPath $Folder -PathType Container) {
        $gci = @{ LiteralPath = $Folder; File = $true; ErrorAction = 'SilentlyContinue' }
        if ($Storage.Recurse) { $gci.Recurse = $true }
        $index.Files = @(Get-ChildItem @gci)
    }
    $script:FolderCache[$Folder] = $index
    return $index
}

function Get-FileSha256 {
    param([string]$Path)
    return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
}

# 添付と中身が同じファイルがあるか → なければ同じ名前のファイルがあるか
function Find-StoredFile {
    param([string]$TempFile, [string]$FileName, [string[]]$Folders, [switch]$HashOnly)
    $hash = Get-FileSha256 $TempFile
    $size = (Get-Item -LiteralPath $TempFile).Length
    foreach ($f in $Folders) {
        $idx = Get-FolderIndex $f
        foreach ($file in $idx.Files) {
            if ($file.Length -ne $size) { continue }
            if (-not $idx.Hashes.ContainsKey($file.FullName)) {
                try { $idx.Hashes[$file.FullName] = Get-FileSha256 $file.FullName } catch { $idx.Hashes[$file.FullName] = '' }   # 開けないファイルは飛ばす
            }
            if ($idx.Hashes[$file.FullName] -eq $hash) { return [pscustomobject]@{ Result = '済'; How = '中身が一致'; Path = $file.FullName } }
        }
    }
    if ($HashOnly) { return [pscustomobject]@{ Result = '未'; How = ''; Path = '' } }
    $want = ConvertTo-MatchText $FileName
    foreach ($f in $Folders) {
        $hit = (Get-FolderIndex $f).Files | Where-Object { (ConvertTo-MatchText $_.Name) -ieq $want } | Select-Object -First 1
        if ($hit) { return [pscustomobject]@{ Result = '要確認'; How = '同じ名前のファイルはあるが中身が違う'; Path = $hit.FullName } }
    }
    return [pscustomobject]@{ Result = '未'; How = ''; Path = '' }
}

# 取引先名を含むファイルがあるか（リンクで届いた請求書・画像の請求書用）
function Find-StoredByKeyword {
    param([string[]]$Keywords, [string[]]$Folders)
    $kws = @($Keywords | ForEach-Object { ConvertTo-MatchText $_ } | Where-Object { $_ })
    if ($kws.Count -eq 0) { return [pscustomobject]@{ Result = '要確認'; How = '取引先名が分からない（config.json の Vendors に登録すると判定できます）'; Path = '' } }
    $hits = @()
    foreach ($f in $Folders) { $hits += @((Get-FolderIndex $f).Files | Where-Object { Test-ContainsAny (ConvertTo-MatchText $_.Name) $kws }) }
    if ($hits.Count -gt 0) {
        return [pscustomobject]@{ Result = '済(推定)'; How = '取引先名を含むファイルあり'; Path = (($hits | Select-Object -ExpandProperty FullName -Unique) -join ' | ') }
    }
    return [pscustomobject]@{ Result = '未'; How = ''; Path = '' }
}

function Get-Vendor {
    param([string]$SenderAddress)
    foreach ($v in @($Config.Vendors)) { if (Test-MatchAny $SenderAddress $v.SenderPatterns) { return $v } }
    return $null
}

function Get-VendorKeywords {
    param($Vendor, [string]$SenderName)
    if ($Vendor -and $Vendor.FileKeywords) { return @($Vendor.FileKeywords) }
    $k = Get-CompanyKeyword $SenderName
    if ($k) { return @($k) }
    return @()
}

# ---------------------------------------------------------------------------
# 添付の中身の確認
#   PDF・画像 … Windows 標準の文字認識（OCR）/ Excel・Word・PowerPoint … 中の文字 / ZIP … 中のファイル名
#   添付を「開く」「実行する」ことはしない。中身は文字として読むだけ
# ---------------------------------------------------------------------------
function Save-AttTemp {
    param($A)
    if (-not $A.Temp) {
        $p = Join-Path $TempDir ([Guid]::NewGuid().ToString('N') + '_' + (Get-SafeFileName $A.Name))
        $A.Att.SaveAsFile($p)
        $A.Temp = $p
    }
    return $A.Temp
}

# 中身の文字に「請求書らしさ」があるか → 見つかった根拠を返す（なければ空）
function Find-InvoiceEvidence {
    param([string]$Text)
    $t = ConvertTo-MatchText $Text
    if (-not $t) { return '' }
    foreach ($w in @($Det.Keywords)) {
        $k = ConvertTo-MatchText ([string]$w)
        if ($k -and $t.IndexOf($k, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return "「$w」" }
    }
    # 「請求書」の文字がなくても、インボイスの登録番号（T＋13桁）と金額・支払いの記載があれば請求書とみなす
    if ($Insp.UseRegistrationNumber -and $t -match 'T\d{13}' -and (Test-ContainsAny $t @('合計', '金額', '税込', '消費税', 'お支払', '支払期限', '振込'))) {
        return '登録番号と金額の記載'
    }
    return ''
}

# Excel / Word / PowerPoint（新形式）の文字
function Get-OfficeText {
    param([string]$Path)
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $sb = New-Object System.Text.StringBuilder
        foreach ($e in $zip.Entries) {
            if ($e.FullName -notmatch '^(xl/sharedStrings\.xml|xl/worksheets/sheet\d+\.xml|word/document\.xml|word/header\d*\.xml|ppt/slides/slide\d+\.xml)$') { continue }
            if ($e.Length -gt 20MB) { continue }
            $reader = New-Object System.IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
            try { [void]$sb.Append(($reader.ReadToEnd() -replace '<[^>]+>', ' ')) } finally { $reader.Dispose() }
            if ($sb.Length -gt 2000000) { break }
        }
        return $sb.ToString()
    } finally { $zip.Dispose() }
}

# ZIP の中のファイル名（展開はしない）
function Get-ZipNames {
    param([string]$Path)
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Read, [Text.Encoding]::GetEncoding(932))
    try { return (@($zip.Entries | ForEach-Object { $_.FullName }) -join ' ') } finally { $zip.Dispose() }
}

# --- 文字認識（最初に使うときだけ準備） ---
$script:OcrReady   = $null
$script:OcrNote    = ''
$script:OcrSkipped = 0
function Initialize-Ocr {
    if ($null -ne $script:OcrReady) { return $script:OcrReady }
    $script:OcrReady = $false
    if ($PSVersionTable.PSEdition -eq 'Core') { $script:OcrNote = 'PowerShell 7 では文字認識を使えません（bat から起動してください）'; return $false }
    try {
        Add-Type -AssemblyName System.Runtime.WindowsRuntime
        $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
        $null = [Windows.Storage.FileAccessMode, Windows.Storage, ContentType = WindowsRuntime]
        $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
        $null = [Windows.Storage.Streams.IRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
        $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
        $null = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType = WindowsRuntime]
        $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
        $null = [Windows.Graphics.Imaging.BitmapTransform, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
        $null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
        $null = [Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType = WindowsRuntime]
        $null = [Windows.Media.Ocr.OcrResult, Windows.Media.Ocr, ContentType = WindowsRuntime]
        $null = [Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]
        $methods = [System.WindowsRuntimeSystemExtensions].GetMethods()
        $script:AsTaskOp = $methods | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
        $script:AsTaskAction = $methods | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
        $lang = New-Object Windows.Globalization.Language ([string]$Insp.OcrLanguage)
        $script:OcrEngine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
        if (-not $script:OcrEngine) { $script:OcrNote = '日本語の文字認識機能がインストールされていません'; return $false }
        $script:OcrMaxDim = [int][Windows.Media.Ocr.OcrEngine]::MaxImageDimension
        $script:OcrReady = $true
    } catch {
        $script:OcrNote = "文字認識の準備に失敗しました（$($_.Exception.Message)）"
    }
    return $script:OcrReady
}
function Wait-WinRt {
    param($Operation, [Type]$ResultType)
    $task = $script:AsTaskOp.MakeGenericMethod($ResultType).Invoke($null, @($Operation))
    $null = $task.Wait(-1)
    return $task.Result
}
function Wait-WinRtAction {
    param($Operation)
    $task = $script:AsTaskAction.Invoke($null, @($Operation))
    $null = $task.Wait(-1)
}

# 画像のストリームを文字認識
function Read-OcrStream {
    param($Stream)
    $Stream.Seek(0)
    $dec = Wait-WinRt ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($Stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $pw = [double]$dec.PixelWidth; $ph = [double]$dec.PixelHeight
    $scale = [Math]::Min(1.0, $script:OcrMaxDim / [Math]::Max($pw, $ph))
    $tf = New-Object Windows.Graphics.Imaging.BitmapTransform
    $tf.ScaledWidth  = [uint32][Math]::Max(1, [Math]::Floor($pw * $scale))
    $tf.ScaledHeight = [uint32][Math]::Max(1, [Math]::Floor($ph * $scale))
    $bmp = Wait-WinRt ($dec.GetSoftwareBitmapAsync(
            [Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8,
            [Windows.Graphics.Imaging.BitmapAlphaMode]::Premultiplied,
            $tf,
            [Windows.Graphics.Imaging.ExifOrientationMode]::RespectExifOrientation,
            [Windows.Graphics.Imaging.ColorManagementMode]::DoNotColorManage)) ([Windows.Graphics.Imaging.SoftwareBitmap])
    try {
        $res = Wait-WinRt ($script:OcrEngine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
        return [string]$res.Text
    } finally { $bmp.Dispose() }
}

# PDF（先頭から Inspection.MaxPdfPages ページ）または画像を文字認識
function Get-OcrText {
    param([string]$Path, [string]$Kind)
    $sf = Wait-WinRt ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
    if ($Kind -ne 'PDF') {
        $stream = Wait-WinRt ($sf.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        try { return (Read-OcrStream $stream) } finally { $stream.Dispose() }
    }
    $pdf = Wait-WinRt ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($sf)) ([Windows.Data.Pdf.PdfDocument])
    $pages = [Math]::Min([int]$pdf.PageCount, [Math]::Max(1, [int]$Insp.MaxPdfPages))
    $text = ''
    for ($i = 0; $i -lt $pages; $i++) {
        $page = $pdf.GetPage([uint32]$i)
        $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
        try {
            $opt = New-Object Windows.Data.Pdf.PdfPageRenderOptions
            $w = [Math]::Min([double]$script:OcrMaxDim, [double]$page.Size.Width * 2.5)
            $h = [double]$page.Size.Height * ($w / [double]$page.Size.Width)
            if ($h -gt $script:OcrMaxDim) { $w = $w * ($script:OcrMaxDim / $h) }
            $opt.DestinationWidth = [uint32][Math]::Floor($w)
            Wait-WinRtAction ($page.RenderToStreamAsync($stream, $opt))
            $text += ' ' + (Read-OcrStream $stream)
        } finally {
            $stream.Dispose()
            $page.Dispose()
        }
        if (Find-InvoiceEvidence $text) { break }   # 見つかったら残りのページは読まない
    }
    return $text
}

# 確認結果の記録（ファイルのハッシュ値 → 見つかった根拠）。中身の文字そのものは保存しない
$script:InspectCachePath = Join-Path $ScriptDir 'inspect_cache.json'
$script:InspectCache = @{}
if (Test-Path -LiteralPath $script:InspectCachePath) {
    try {
        (Get-Content -LiteralPath $script:InspectCachePath -Raw -Encoding UTF8 | ConvertFrom-Json).PSObject.Properties |
            ForEach-Object { $script:InspectCache[$_.Name] = [string]$_.Value }
    } catch { }
}

# 請求書に書かれた日付の月（請求月）を読み取る
#   「請求日」「発行日」などの見出しのすぐ後の日付 → なければ最初の日付。支払期限などの後ろの日付は使わない
$DatePatterns = @(
    '(?<![\d\-/.])(?<y>20\d{2})年(?<m>\d{1,2})月(?<d>\d{1,2})日?',
    '令和(?<r>\d{1,2}|元)年(?<m>\d{1,2})月(?<d>\d{1,2})日?',
    '(?<![\d\-/.])(?<y>20\d{2})[/.\-](?<m>\d{1,2})[/.\-](?<d>\d{1,2})(?!\d)',
    '(?<![A-Za-z\d])R(?<r>\d{1,2})[/.\-](?<m>\d{1,2})[/.\-](?<d>\d{1,2})(?!\d)'
)
$script:LastIgnoredDate = ''   # 直前の Find-InvoiceDate で「請求日として使わなかった、見出しのない日付」
function Find-InvoiceDate {
    param([string]$Text, [datetime]$Received)
    $script:LastIgnoredDate = ''
    $t = ConvertTo-MatchText $Text
    if (-not $t) { return $null }
    $labels   = @($Config.InvoiceDate.Labels | ForEach-Object { ConvertTo-MatchText $_ } | Where-Object { $_ })
    $excludes = @($Config.InvoiceDate.ExcludeLabels | ForEach-Object { ConvertTo-MatchText $_ } | Where-Object { $_ })
    $cands = @()
    foreach ($p in $DatePatterns) {
        foreach ($m in [regex]::Matches($t, $p)) {
            if ($m.Groups['y'].Success) { $y = ConvertTo-Int $m.Groups['y'].Value }
            else {
                if ($m.Groups['r'].Value -eq '元') { $rr = 1 } else { $rr = ConvertTo-Int $m.Groups['r'].Value }
                $y = 2018 + $rr
            }
            $mo = ConvertTo-Int $m.Groups['m'].Value
            $d  = ConvertTo-Int $m.Groups['d'].Value
            if ($y -lt 2000 -or $y -gt 2100 -or $mo -lt 1 -or $mo -gt 12 -or $d -lt 1 -or $d -gt 31) { continue }
            try { $dt = (Get-Date -Year $y -Month $mo -Day $d).Date } catch { continue }   # 11月31日などはない日付
            if ([Math]::Abs(($dt - $Received.Date).TotalDays) -gt 400) { continue }   # 受信日から離れすぎた日付は使わない
            $from = [Math]::Max(0, $m.Index - 12)
            $ctx = $t.Substring($from, $m.Index - $from)
            if (Test-ContainsAny $ctx $excludes) { continue }
            $cands += [pscustomobject]@{ Date = $dt; Pos = $m.Index; Labeled = (Test-ContainsAny $ctx $labels) }
        }
    }
    if ($cands.Count -eq 0) { return $null }
    # ① 「請求日」「発行日」などの見出しのすぐ後の日付
    $pick = @($cands | Where-Object { $_.Labeled } | Sort-Object Pos) | Select-Object -First 1
    if ($pick) { return $pick.Date }
    # ② 見出しのない日付は、受信日に近いものだけ請求日とみなす（別の意味の日付を拾わないため）
    $before = [int]$Config.InvoiceDate.UnlabeledMaxDaysBefore
    if ($before -le 0) { $before = 45 }
    $after = [int]$Config.InvoiceDate.UnlabeledMaxDaysAfter
    if ($after -le 0) { $after = 7 }
    $ordered = @($cands | Sort-Object Pos)
    foreach ($c in $ordered) {
        $gap = ($c.Date - $Received.Date).TotalDays
        if ($gap -ge (0 - $before) -and $gap -le $after) { return $c.Date }
    }
    $script:LastIgnoredDate = $ordered[0].Date.ToString('yyyy-MM-dd')
    return $null
}

# ---------------------------------------------------------------------------
# 内容での照合用の情報（登録番号・請求金額・請求書の日付）
# ---------------------------------------------------------------------------
$AmountLabels  = @('ご請求金額', '御請求金額', '請求金額', '今回ご請求額', 'ご請求額', '請求額', '請求合計', 'お支払金額', 'お支払い金額', 'ご利用金額', '税込合計', '合計金額', '総合計', '合計')
$AmountPattern = '[¥\\]?(\d{1,3}(?:[,.]\d{3})+|\d{4,9})'
function Find-TotalAmount {
    param([string]$t)
    foreach ($lab in $AmountLabels) {
        $i = $t.IndexOf($lab, [StringComparison]::Ordinal)
        while ($i -ge 0) {
            $start = $i + $lab.Length
            $after = $t.Substring($start, [Math]::Min(30, $t.Length - $start))
            $m = [regex]::Match($after, '^.{0,12}?' + $AmountPattern)
            if ($m.Success) { return [long]($m.Groups[1].Value -replace '[,.]', '') }
            $i = $t.IndexOf($lab, $i + 1, [StringComparison]::Ordinal)
        }
    }
    # 見出しがなければ、「¥」か「円」が付いた金額のうち一番大きいもの
    $vals = @()
    foreach ($m in [regex]::Matches($t, '[¥\\](\d{1,3}(?:[,.]\d{3})+|\d{4,9})')) { $vals += [long]($m.Groups[1].Value -replace '[,.]', '') }
    foreach ($m in [regex]::Matches($t, '(\d{1,3}(?:[,.]\d{3})+|\d{4,9})円')) { $vals += [long]($m.Groups[1].Value -replace '[,.]', '') }
    if ($vals.Count -gt 0) { return [long](($vals | Measure-Object -Maximum).Maximum) }
    return 0
}

# 振込先の口座番号を読み取る（空白を除いた文字から）。Numbers＝比べる用（先頭の0を除く）、Texts＝表示用
$AccountPatterns = @(
    '(?<t>普通|当座|貯蓄|\(普\)|\(当\))\)?(?:預金)?\)?(?:口座)?(?:番号)?(?:No\.?)?[:.]?(?<n>\d{6,8})(?!\d)',
    '口座(?:番号|No\.?)[:.]?(?<t>普通|当座)?(?:預金)?[:.]?(?<n>\d{6,8})(?!\d)',
    '記号(?<k>\d{5})-?\d?番号(?<n>\d{6,8})(?!\d)'
)
$BankPattern = '(?<b>[\p{L}]{1,12}?(?:銀行|信用金庫|信金|信用組合|労働金庫|農協|農業協同組合))(?<s>[\p{L}]{0,10}?(?:支店|出張所|営業部|本店))?'
function Find-BankAccounts {
    param([string]$t)
    $nums = @(); $texts = @()
    foreach ($p in $AccountPatterns) {
        foreach ($m in [regex]::Matches($t, $p, 'IgnoreCase')) {
            $n = $m.Groups['n'].Value.TrimStart('0')
            if (-not $n -or $nums -contains $n) { continue }
            $from = [Math]::Max(0, $m.Index - 24)
            $look = $t.Substring($from, $m.Index - $from)
            $bank = ''
            $bms = [regex]::Matches($look, $BankPattern)
            if ($bms.Count -gt 0) {
                $bm = $bms[$bms.Count - 1]
                $bank = ($bm.Groups['b'].Value -replace '^(お?振込先|取引銀行|銀行名|振込口座|お?振込|口座)', '') + $bm.Groups['s'].Value
            }
            if ($m.Groups['k'].Success) { $bank = 'ゆうちょ銀行 記号' + $m.Groups['k'].Value }
            $typ = ($m.Groups['t'].Value -replace '[()]', '')
            $disp = ((@($bank, $typ, $m.Groups['n'].Value) | Where-Object { $_ }) -join ' ') -replace '[;|]', ''
            $nums += $n
            $texts += $disp
        }
    }
    return [pscustomobject]@{ Numbers = $nums; Texts = $texts }
}

# 文字 → 「登録番号|登録番号;金額;日付」の形の文字列
function Get-InvoiceFeatures {
    param([string]$Text, [datetime]$Received)
    $t = ConvertTo-MatchText $Text
    if (-not $t) { return '' }
    $regs = @([regex]::Matches($t, 'T\d{13}') | ForEach-Object { $_.Value } | Select-Object -Unique)
    $amt  = Find-TotalAmount $t
    $d    = Find-InvoiceDate $Text $Received
    $ignored = [string]$script:LastIgnoredDate
    $ds = ''
    if ($d) { $ds = $d.ToString('yyyy-MM-dd') }
    # 中に出てくる業者一覧の会社名（請求書には発行した会社の名前が載っている）
    $vn = @()
    foreach ($v in (Get-VendorList)) {
        if ($v.Core -and $v.Core.Length -ge 3 -and $t.Contains($v.Core)) { $vn += $v.Core }
        elseif ($v.Core -and $v.Core.Length -ge 2 -and $t.Contains((ConvertTo-MatchText $v.Name))) { $vn += $v.Core }
    }
    $vn = @($vn | Select-Object -Unique)
    $ba = Find-BankAccounts $t
    return (($regs -join '|') + ';' + [string]$amt + ';' + $ds + ';' + ($vn -join '|') + ';' + ($ba.Numbers -join '|') + ';' + ($ba.Texts -join '|') + ';' + $ignored)
}
function ConvertFrom-Features {
    param([string]$s)
    $p = ([string]$s) -split ';'
    $o = [pscustomobject]@{ Regs = @(); Amount = [long]0; Date = ''; Vendors = @(); Accounts = @(); AccountTexts = @(); Ignored = '' }
    if ($p.Count -ge 1 -and $p[0]) { $o.Regs = @($p[0] -split '\|' | Where-Object { $_ }) }
    if ($p.Count -ge 2 -and $p[1]) { $o.Amount = [long]$p[1] }
    if ($p.Count -ge 3) { $o.Date = [string]$p[2] }
    if ($p.Count -ge 4 -and $p[3]) { $o.Vendors = @($p[3] -split '\|' | Where-Object { $_ }) }
    if ($p.Count -ge 5 -and $p[4]) { $o.Accounts = @($p[4] -split '\|' | Where-Object { $_ }) }
    if ($p.Count -ge 6 -and $p[5]) { $o.AccountTexts = @($p[5] -split '\|') }
    if ($p.Count -ge 7) { $o.Ignored = [string]$p[6] }
    return $o
}
# 同じ請求書とみなす：金額が一致し、登録番号か日付も一致／または登録番号と日付の両方が一致
function Test-SameInvoice {
    param($A, $B)
    $amt  = ($A.Amount -gt 0 -and $A.Amount -eq $B.Amount)
    $reg  = (@($A.Regs | Where-Object { $B.Regs -contains $_ }).Count -gt 0)
    $date = ($A.Date -and $A.Date -eq $B.Date)
    return (($amt -and ($reg -or $date)) -or ($reg -and $date))
}
function Test-UsableFeatures {
    param($F)
    return (($F.Amount -gt 0 -and ($F.Regs.Count -gt 0 -or $F.Date)) -or ($F.Regs.Count -gt 0 -and $F.Date))
}

# 請求書の日付の月（請求月）
function Find-InvoiceMonth {
    param([string]$Text, [datetime]$Received)
    $d = Find-InvoiceDate $Text $Received
    if ($d) { return (Get-Date -Year $d.Year -Month $d.Month -Day 1).Date }
    return $null
}

# 添付1件の中身に請求書らしさがあるか ＋ 請求書の日付の月
function Get-AttachmentFinding {
    param($A, [datetime]$Received = (Get-Date))
    $how = ''
    if ($A.Kind -eq 'PDF') { $how = 'PDFの文字認識' }
    elseif ($A.Kind -eq '画像') { $how = '画像の文字認識' }
    elseif ($A.Kind -eq 'Excel等') { $how = 'Excel・Wordの文字' }
    elseif ($A.Kind -eq 'ZIP') { $how = 'ZIPの中のファイル名' }
    $path = Save-AttTemp $A
    $hash = Get-FileSha256 $path
    $dateKey = "$hash#month2"
    $featKey = "$hash#feat4"
    if ($script:InspectCache.ContainsKey($hash) -and $script:InspectCache.ContainsKey($dateKey) -and $script:InspectCache.ContainsKey($featKey)) {
        $cm = $null
        if ($script:InspectCache[$dateKey]) { $cm = [datetime]::ParseExact([string]$script:InspectCache[$dateKey], 'yyyy-MM', $null) }
        return [pscustomobject]@{ Found = [string]$script:InspectCache[$hash]; How = $how; Note = ''; Month = $cm; Feat = [string]$script:InspectCache[$featKey] }
    }
    $text = ''; $note = ''; $cache = $true
    try {
        if ($A.Kind -eq 'PDF' -or $A.Kind -eq '画像') {
            if (Initialize-Ocr) { $text = Get-OcrText $path $A.Kind }
            else { $script:OcrSkipped++; $cache = $false }
        }
        elseif ($A.Kind -eq 'Excel等') { $text = Get-OfficeText $path }
        elseif ($A.Kind -eq 'ZIP') { $text = Get-ZipNames $path }
    } catch {
        $note = '中身を読めませんでした（パスワード付き・壊れたファイルなど）'; $cache = $false
    }
    $found = Find-InvoiceEvidence $text
    $month = $null; $feat = ''
    if ($A.Kind -ne 'ZIP') {
        $month = Find-InvoiceMonth $text $Received
        $feat  = Get-InvoiceFeatures $text $Received
    }
    if ($cache) {
        $script:InspectCache[$hash] = $found
        if ($month) { $script:InspectCache[$dateKey] = $month.ToString('yyyy-MM') } else { $script:InspectCache[$dateKey] = '' }
        $script:InspectCache[$featKey] = $feat
    }
    return [pscustomobject]@{ Found = $found; How = $how; Note = $note; Month = $month; Feat = $feat }
}

# ---------------------------------------------------------------------------
# 業者一覧（Excel）との照合
#   差出人が一覧の業者か：メールアドレスが一致 → ドメインが一致（共用のメールサービスは除く）→ 差出人名・本文の会社名
# ---------------------------------------------------------------------------
function Get-AddrDomain {
    param([string]$Addr)
    if ($Addr -match '@([^@>\s]+)\s*>?\s*$') { return $Matches[1].ToLower().Trim().TrimEnd('.') }
    return ''
}
# 「mail.example.co.jp」→「example.co.jp」
function Get-BaseDomain {
    param([string]$HostName)
    $p = @($HostName.ToLower().TrimEnd('.') -split '\.' | Where-Object { $_ })
    if ($p.Count -ge 3 -and $p[-1] -eq 'jp' -and @('co', 'ne', 'or', 'ac', 'go', 'ed', 'gr', 'lg', 'ad') -contains $p[-2]) { return ($p[-3..-1] -join '.') }
    if ($p.Count -ge 2) { return ($p[-2..-1] -join '.') }
    return $HostName.ToLower()
}

# ZIP（xlsx）の中の XML を読む（XmlDocument がばらばらにならないよう , を付けて返す）
function Get-ZipXml {
    param($Zip, [string]$Name)
    $e = $Zip.GetEntry($Name)
    if (-not $e) { return $null }
    $reader = New-Object System.IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
    try {
        $x = New-Object System.Xml.XmlDocument
        $x.LoadXml($reader.ReadToEnd())
    } finally { $reader.Dispose() }
    return ,$x
}

# Excel（xlsx）の1シートを、行ごとの「列記号 → 文字」の一覧として読む（Excel は不要）
function Read-XlsxRows {
    param([string]$Path, [string]$SheetName)
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $nsMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $nsRel  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    # Excel で開いたままでも読めるよう、一時フォルダにコピーしてから読む
    $tmp = Join-Path $TempDir ([Guid]::NewGuid().ToString('N') + '.xlsx')
    Copy-Item -LiteralPath $Path -Destination $tmp
    $zip = [IO.Compression.ZipFile]::OpenRead($tmp)
    try {
        $wb = Get-ZipXml $zip 'xl/workbook.xml'
        $nm = New-Object System.Xml.XmlNamespaceManager($wb.NameTable)
        $nm.AddNamespace('x', $nsMain)
        $sheets = @($wb.SelectNodes('//x:sheets/x:sheet', $nm))
        $sheet = $null
        foreach ($sh in $sheets) { if ($sh.GetAttribute('name') -eq $SheetName) { $sheet = $sh } }
        if (-not $sheet) { $sheet = $sheets[0] }
        $rid = $sheet.GetAttribute('id', $nsRel)

        $rels = Get-ZipXml $zip 'xl/_rels/workbook.xml.rels'
        $target = ''
        foreach ($rel in $rels.DocumentElement.ChildNodes) {
            if ($rel.NodeType -eq 'Element' -and $rel.GetAttribute('Id') -eq $rid) { $target = $rel.GetAttribute('Target') }
        }
        if ($target.StartsWith('/')) { $target = $target.TrimStart('/') } else { $target = 'xl/' + $target }

        # 共有文字列（ふりがなは読まない）
        $strings = New-Object System.Collections.Generic.List[string]
        $sst = Get-ZipXml $zip 'xl/sharedStrings.xml'
        if ($sst) {
            $nm2 = New-Object System.Xml.XmlNamespaceManager($sst.NameTable)
            $nm2.AddNamespace('x', $nsMain)
            foreach ($si in $sst.SelectNodes('//x:si', $nm2)) {
                $strings.Add(((@($si.SelectNodes('./x:t | ./x:r/x:t', $nm2) | ForEach-Object { $_.InnerText })) -join ''))
            }
        }

        $sx = Get-ZipXml $zip $target
        $nm3 = New-Object System.Xml.XmlNamespaceManager($sx.NameTable)
        $nm3.AddNamespace('x', $nsMain)
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($row in $sx.SelectNodes('//x:sheetData/x:row', $nm3)) {
            $cells = @{}
            foreach ($c in $row.SelectNodes('./x:c', $nm3)) {
                $col = ($c.GetAttribute('r') -replace '\d', '')
                $t = $c.GetAttribute('t')
                $v = $c.SelectSingleNode('./x:v', $nm3)
                $val = ''
                if ($t -eq 's' -and $v) { $idx = [int]$v.InnerText; if ($idx -lt $strings.Count) { $val = $strings[$idx] } }
                elseif ($t -eq 'inlineStr') { $val = ((@($c.SelectNodes('./x:is/x:t | ./x:is/x:r/x:t', $nm3) | ForEach-Object { $_.InnerText })) -join '') }
                elseif ($v) { $val = $v.InnerText }
                $cells[$col] = [string]$val
            }
            $rows.Add($cells)
        }
        return ,$rows.ToArray()
    } finally {
        $zip.Dispose()
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
    }
}

$script:VendorList = $null
$script:VendorDomainNames = @{}
$script:VendorListNote = ''
function Get-VendorList {
    if ($null -ne $script:VendorList) { return ,$script:VendorList }
    $script:VendorList = @()
    $vl = $Config.VendorList
    if (-not $vl -or -not [string]$vl.Path) { return ,$script:VendorList }
    $path = [string]$vl.Path
    if (-not [IO.Path]::IsPathRooted($path)) { $path = [IO.Path]::GetFullPath((Join-Path $ScriptDir $path)) }
    if (-not (Test-Path -LiteralPath $path)) { $script:VendorListNote = "業者一覧のファイルが見つかりません（$path）"; return ,$script:VendorList }
    try {
        $rows = Read-XlsxRows $path ([string]$vl.Sheet)
        # 見出しの行（「業者」と書かれた行）を探す
        $start = -1; $nameCol = ''; $mailCol = ''
        for ($i = 0; $i -lt $rows.Count; $i++) {
            $nc = ''; $mc = ''
            foreach ($k in @($rows[$i].Keys)) {
                $v = ([string]$rows[$i][$k]).Trim()
                if ($v -eq [string]$vl.NameHeader) { $nc = $k }
                if ($v -eq [string]$vl.EmailHeader) { $mc = $k }
            }
            if ($nc) { $start = $i + 1; $nameCol = $nc; $mailCol = $mc; break }
        }
        if ($start -lt 0) { $script:VendorListNote = "業者一覧に見出し「$($vl.NameHeader)」が見つかりません"; return ,$script:VendorList }
        $list = New-Object System.Collections.Generic.List[object]
        for ($i = $start; $i -lt $rows.Count; $i++) {
            $r = $rows[$i]
            $name = ''
            if ($r.ContainsKey($nameCol)) { $name = ([string]$r[$nameCol]).Trim() }
            $mails = @()
            if ($mailCol -and $r.ContainsKey($mailCol)) {
                $mails = @(([string]$r[$mailCol]) -split '[\s;,、／/]+' | Where-Object { $_ -match '@' } | ForEach-Object { $_.Trim().ToLower() })
            }
            if (-not $name -and $mails.Count -eq 0) { continue }
            $doms = @($mails | ForEach-Object { Get-BaseDomain (Get-AddrDomain $_) } | Where-Object { $_ } | Select-Object -Unique)
            $list.Add([pscustomobject]@{ Name = $name; Core = (ConvertTo-MatchText (Get-CompanyKeyword $name)); Mails = $mails; Domains = $doms })
            foreach ($d in $doms) {
                if (-not $script:VendorDomainNames.ContainsKey($d)) { $script:VendorDomainNames[$d] = @{} }
                $script:VendorDomainNames[$d][(ConvertTo-MatchText $name)] = $name
            }
        }
        $script:VendorList = $list.ToArray()
    } catch {
        $script:VendorListNote = "業者一覧を読み込めませんでした（$($_.Exception.Message)）"
        $script:VendorList = @()
    }
    return ,$script:VendorList
}

# リンクで届いた請求書の取引先名の候補：差出人名 ＋ 件名・本文に出てくる業者一覧の会社名
function Get-LinkVendorKeys {
    param([string]$Subject, [string]$Text, $Vendor, [string]$SenderNm)
    $keys = @(Get-VendorKeywords $Vendor $SenderNm)
    $t = ConvertTo-MatchText "$Subject $Text"
    foreach ($v in (Get-VendorList)) {
        if ($v.Core -and $v.Core.Length -ge 2 -and $t.Contains($v.Core)) { $keys += $v.Core }
    }
    return @($keys | Where-Object { $_ } | Select-Object -Unique)
}

# 差出人が業者一覧にあるか → 「あり（…）」「なし」。一覧を使わない設定なら空
function Find-ListedVendor {
    param([string]$SenderAdr, [string]$SenderNm, [string]$Body)
    $list = Get-VendorList
    if ($list.Count -eq 0) { return '' }
    $adr = ([string]$SenderAdr).ToLower().Trim()
    foreach ($v in $list) { if ($v.Mails -contains $adr) { return "あり（メールアドレス一致：$($v.Name)）" } }
    $d = Get-AddrDomain $adr
    if ($d) {
        $bd = Get-BaseDomain $d
        $shared = @($Config.VendorList.SharedDomains) -contains $bd
        if (-not $shared -and $script:VendorDomainNames.ContainsKey($bd) -and $script:VendorDomainNames[$bd].Count -eq 1) {
            return "あり（ドメイン一致：$(@($script:VendorDomainNames[$bd].Values)[0])）"
        }
    }
    $nm = ConvertTo-MatchText $SenderNm
    foreach ($v in $list) { if ($v.Core -and $v.Core.Length -ge 2 -and $nm.Contains($v.Core)) { return "あり（差出人名が一致：$($v.Name)）" } }
    $b = [string]$Body
    $head = ConvertTo-MatchText ($b.Substring(0, [Math]::Min(1500, $b.Length)))
    foreach ($v in $list) { if ($v.Core -and $v.Core.Length -ge 3 -and $head.Contains($v.Core)) { return "あり（本文に会社名：$($v.Name)）" } }
    return 'なし'
}

# ---------------------------------------------------------------------------
# Outlook
# ---------------------------------------------------------------------------
function Get-MapiProp {
    param($Item, [string]$Prop)
    try { return $Item.PropertyAccessor.GetProperty($Prop) } catch { return $null }
}

function Get-SenderSmtp {
    param($Mail)
    try {
        if ($Mail.SenderEmailType -eq 'EX') {
            $ex = $Mail.Sender.GetExchangeUser()
            if ($ex) { return [string]$ex.PrimarySmtpAddress }
        }
    } catch { }
    return [string]$Mail.SenderEmailAddress
}

function Get-MailKey {
    param($Mail)
    $id = [string](Get-MapiProp $Mail $PR_INTERNET_MESSAGE_ID)
    if ($id) { return $id.Trim() }
    return ('{0}|{1}|{2}' -f $Mail.Subject, ([datetime]$Mail.ReceivedTime).ToString('yyyyMMddHHmmss'), $Mail.SenderEmailAddress)
}

# 102=返信 103=全員に返信
function Test-Replied {
    param($Mail)
    $v = Get-MapiProp $Mail $PR_LAST_VERB_EXECUTED
    return ($v -eq 102 -or $v -eq 103)
}

function Get-FlagText {
    param($Mail)
    $st = 0
    try { $st = [int]$Mail.FlagStatus } catch { }
    if ($st -eq 1) { return '完了' }
    if ($st -eq 2) { return '赤旗' }
    return 'なし'
}

# 本文に埋め込まれた画像（署名のロゴなど）か
function Test-InlineAttachment {
    param($Att, [string]$HtmlBody)
    $cid = [string](Get-MapiProp $Att $PR_ATTACH_CONTENT_ID)
    if ($cid -and $HtmlBody -and $HtmlBody.IndexOf("cid:$cid", [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
    if (Get-MapiProp $Att $PR_ATTACHMENT_HIDDEN) { return $true }
    return $false
}

function Resolve-OutlookFolder {
    param($Namespace, [string]$Mailbox, [string]$FolderPath)
    if ([string]::IsNullOrWhiteSpace($Mailbox)) { $current = $Namespace.GetDefaultFolder(6).Parent }
    else { $current = $Namespace.Folders.Item($Mailbox) }
    foreach ($part in ($FolderPath -split '[\\/]')) {
        if (-not $part) { continue }
        $next = $null
        try { $next = $current.Folders.Item($part) } catch { }
        if (-not $next) { throw "Outlook のフォルダが見つかりません: 「$part」（設定: $FolderPath）" }
        $current = $next
    }
    return $current
}

function Get-AllFolders {
    param($Folder, [bool]$IncludeSubfolders)
    $list = @($Folder)
    if ($IncludeSubfolders) { foreach ($sub in $Folder.Folders) { $list += Get-AllFolders $sub $true } }
    return $list
}

# 検索フォルダー（お気に入りにある、受信メールをまとめたもの）を名前で探す
function Find-SearchFolder {
    param($Namespace, [string]$Mailbox, [string]$Name)
    $stores = @()
    if ($Mailbox) { try { $stores += $Namespace.Folders.Item($Mailbox).Store } catch { } }
    else { try { $stores += $Namespace.DefaultStore } catch { } }
    try { foreach ($st in $Namespace.Stores) { $stores += $st } } catch { }   # 見つからなければ、ほかのメールボックスも探す
    foreach ($st in $stores) {
        try {
            foreach ($f in $st.GetSearchFolders()) { if ([string]$f.Name -eq $Name) { return $f } }
        } catch { }
    }
    return $null
}

# 分類項目 → 確認者名の一覧
function Get-Confirmers {
    param([string]$Categories)
    $cats  = @(([string]$Categories) -split '\s*[,;、]\s*' | Where-Object { $_ })
    $staff = @($Rules.Staff | Where-Object { $_ })
    if ($staff.Count -gt 0) { return ($cats | Where-Object { $staff -contains $_ } | Select-Object -Unique) }
    $ignore = @($Rules.DefectCategory) + @($Rules.IgnoreCategories) + @($Rules.ExcludeCategories)
    return ($cats | Where-Object { $ignore -notcontains $_ } | Select-Object -Unique)
}

# Outlook との接続が切れたことを示すエラーか
function Test-OutlookDisconnected {
    param($ErrorRecord)
    $e = $ErrorRecord.Exception
    while ($e) {
        if (@(-2147417848, -2147023174, -2147023170) -contains $e.HResult) { return $true }
        $e = $e.InnerException
    }
    return $false
}

# ---------------------------------------------------------------------------
# 一覧の列
# ---------------------------------------------------------------------------
$Columns = @('結果', 'やること', '受信日時', '請求月', '取引先', '業者一覧', '件名', '差出人', '差出人アドレス', '対応段階', '確認者', '不備', '特定案件',
             '種別', '検出根拠', '確認する点', '関連メール', '振込先口座', 'コピー', 'コピー先', '格納', '格納ファイル', '探したフォルダ', '返信',
             'コピー先フラグ', 'コピー元フラグ', '添付ファイル', 'リンク先', '備考', 'Outlookフォルダ', 'EntryID', 'StoreID')
function New-Row {
    $r = [ordered]@{}
    foreach ($c in $Columns) { $r[$c] = '' }
    return $r
}

# ---------------------------------------------------------------------------
# メイン
# ---------------------------------------------------------------------------
# Outlook が開いていなければ、画面ありで起動してから接続
if (-not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)) {
    Write-Host 'Outlook が開いていないため起動します。少しお待ちください...'
    try { Start-Process 'outlook.exe' } catch { throw 'Outlook を起動できませんでした。Outlook を開いてから、もう一度実行してください。' }
    $waited = 0
    while (-not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue) -and $waited -lt 60) { Start-Sleep -Seconds 2; $waited += 2 }
    Start-Sleep -Seconds 15
}
Write-Host 'Outlook に接続しています...（終わるまで Outlook を閉じないでください）'
$outlook = New-Object -ComObject Outlook.Application
$ns      = $outlook.GetNamespace('MAPI')
$mailbox = [string]$Config.Outlook.Mailbox

$since      = (Get-Date).Date.AddDays(-$DaysBack)
$filter     = "[ReceivedTime] >= '" + $since.ToString('g') + "'"
$copyFilter = "[ReceivedTime] >= '" + $since.AddDays(-7).ToString('g') + "'"   # コピーは元の受信日時を引き継ぐ

$results       = New-Object System.Collections.Generic.List[object]
$scopeText     = ''
$mailCount     = 0
$errorCount    = 0
$fatal         = ''

try {
    # --- コピー先フォルダの索引（必要な値だけを控える） ---
    Write-Host ('コピー先フォルダを読み込み中: ' + $Config.Outlook.CopyRootFolder)
    $copyRoot     = Resolve-OutlookFolder $ns $mailbox ([string]$Config.Outlook.CopyRootFolder)
    $copyRootPath = [string]$copyRoot.FolderPath
    $copyIndex    = @{}
    foreach ($cf in (Get-AllFolders $copyRoot $true)) {
        if ($cf.FolderPath -eq $copyRootPath) { continue }
        foreach ($ci in $cf.Items.Restrict($copyFilter)) {
            try {
                if ($ci.Class -ne 43) { continue }
                $k = Get-MailKey $ci
                if (-not $copyIndex.ContainsKey($k)) { $copyIndex[$k] = @() }
                $copyIndex[$k] += [pscustomobject]@{
                    Categories = [string]$ci.Categories
                    FlagText   = (Get-FlagText $ci)
                    Replied    = (Test-Replied $ci)
                    FolderName = [string]$cf.Name
                    FolderPath = [string]$cf.FolderPath
                }
            } finally {
                try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ci) } catch { }
            }
        }
    }

    # --- 調べる範囲 ---
    #   人が確認しているのと同じ検索フォルダー（SearchFolderName）を調べる。見つからなければ設定のフォルダ（受信トレイ）
    $sources = @()
    $sfName = [string]$Config.Outlook.SearchFolderName
    if ($sfName) {
        $sf = Find-SearchFolder $ns $mailbox $sfName
        if ($sf) { $sources += [pscustomobject]@{ Label = "「$sfName」"; Folder = $sf } }
        else { Write-Host "※ 検索フォルダー「$sfName」が見つからないため、設定のフォルダ（$(@($Config.Outlook.Folders) -join '、')）を調べます。" -ForegroundColor Yellow }
    }
    if ($sources.Count -eq 0) {
        foreach ($folderPath in @($Config.Outlook.Folders)) {
            $top = Resolve-OutlookFolder $ns $mailbox ([string]$folderPath)
            foreach ($fd in (Get-AllFolders $top ([bool]$Config.Outlook.IncludeSubfolders))) {
                if (([string]$fd.FolderPath).StartsWith($copyRootPath)) { continue }
                $sources += [pscustomobject]@{ Label = [string]$fd.FolderPath; Folder = $fd }
            }
        }
    }
    $scopeText = (@($sources | ForEach-Object { $_.Label }) -join '、')

    foreach ($src in $sources) {
            Write-Host ('メールを確認中: ' + $src.Label)
            # 直近の日数に絞ってから読む。絞れなかった場合は新しい順に並べ、古いメールに来たら止める
            try { $items = $src.Folder.Items.Restrict($filter) } catch { $items = $src.Folder.Items }
            $sortedNewFirst = $false
            try { $items.Sort('[ReceivedTime]', $true); $sortedNewFirst = $true } catch { }
            $total = [Math]::Max(1, [int]$items.Count)

            foreach ($mail in $items) {
                $atts = @()
                $mailFolder = ''
                $mailStore = ''
                try {
                    if ($mail.Class -ne 43) { continue }   # 43 = メール（会議通知などは除く）
                    # メールが入っているフォルダ（コピー先フォルダの中のコピーは対象外）
                    try {
                        $parent = $mail.Parent
                        $mailFolder = [string]$parent.FolderPath
                        $mailStore = [string]$parent.StoreID
                        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($parent)
                    } catch { }
                    if ($mailFolder -and $mailFolder.StartsWith($copyRootPath)) { continue }
                    if ([datetime]$mail.ReceivedTime -lt $since) { if ($sortedNewFirst) { break } else { continue } }
                    $mailCount++
                    if (($mailCount % 25) -eq 0) {
                        Write-Progress -Activity 'メールを確認中' -Status "$mailCount 件目" -PercentComplete ([Math]::Min(100, 100 * $mailCount / $total))
                    }

                    $subject  = [string]$mail.Subject
                    $body     = [string]$mail.Body
                    $htmlBody = ''
                    try { $htmlBody = [string]$mail.HTMLBody } catch { }

                    if ((Test-ContainsAny $subject $Det.ExcludeSubjectKeywords) -and -not (Test-ContainsAny $subject @('請求'))) { continue }

                    # --- 添付の仕分け（PDF・画像。危険な種類は注意に） ---
                    $warn = @()
                    foreach ($att in $mail.Attachments) {
                        if ($att.Type -ne 1) { continue }   # 1 = 実ファイル
                        $name = [string]$att.FileName
                        $ext  = [IO.Path]::GetExtension($name).ToLower()
                        if (@($Caution.DangerExtensions) -contains $ext) { $warn += "危険な種類の添付: $name"; continue }
                        if ($ext -eq '.pdf') { $kind = 'PDF' }
                        elseif ($ImageExts -contains $ext) {
                            if ([double]$att.Size -lt [double]$Det.MinImageBytes) { continue }   # 署名のロゴなど
                            if (Test-InlineAttachment $att $htmlBody) { continue }               # 本文に埋め込まれた画像
                            $kind = '画像'
                        }
                        elseif ($OfficeExts -contains $ext) { $kind = 'Excel等' }
                        elseif ($ext -eq '.zip') { $kind = 'ZIP' }
                        else { continue }
                        $atts += [pscustomobject]@{ Att = $att; Name = $name; Kind = $kind; Temp = ''; IsInvoice = (Test-ContainsAny $name $Det.Keywords) }
                    }
                    $attNames = (@($atts | ForEach-Object { $_.Name })) -join ' '

                    # --- 請求書メールかどうか ---
                    #   件名・添付ファイル名・添付の中身で見つけた → 確か（$strong）。本文だけ → 後で業者一覧と合わせて判断
                    $newBody = Get-NewBodyPart $body $subject   # 返信の引用部分は除く
                    $reasons = @(); $strong = $false
                    $w = @(Find-MatchedWords $subject $Det.Keywords)
                    if ($w.Count -gt 0) { $reasons += "件名：$($w -join '・')"; $strong = $true }
                    $w = @(Find-MatchedWords $attNames $Det.Keywords)
                    if ($w.Count -gt 0) { $reasons += "添付ファイル名：$($w -join '・')"; $strong = $true }
                    $w = @(Find-MatchedWords $newBody $Det.Keywords)
                    if ($w.Count -gt 0) { $reasons += "本文：$($w -join '・')" }
                    $notes = @()
                    if (-not $strong -and $Insp.Enabled -and $atts.Count -gt 0) {
                        # 件名・添付ファイル名に言葉がなければ、添付の中身を確認
                        $checked = 0
                        foreach ($a in $atts) {
                            if ($checked -ge [int]$Insp.MaxAttachmentsPerMail) { break }
                            if ([double]$a.Att.Size -gt [double]$Insp.MaxFileMB * 1MB) { continue }
                            $checked++
                            $f = Get-AttachmentFinding $a ([datetime]$mail.ReceivedTime)
                            if ($f.Note) { $notes += "$($a.Name)：$($f.Note)" }
                            if ($f.Found) { $a.IsInvoice = $true; $reasons += "添付の中身（$($f.How)で$($f.Found)）"; $strong = $true; break }
                        }
                    }
                    if ($reasons.Count -eq 0) { continue }

                    # 添付が複数あり、ファイル名ではどれが請求書か分からなければ、中身で見分ける
                    if ($Insp.Enabled -and $atts.Count -gt 1 -and @($atts | Where-Object { $_.IsInvoice }).Count -eq 0) {
                        $checked = 0
                        foreach ($a in $atts) {
                            if ($checked -ge [int]$Insp.MaxAttachmentsPerMail) { break }
                            if ([double]$a.Att.Size -gt [double]$Insp.MaxFileMB * 1MB) { continue }
                            $checked++
                            $f = Get-AttachmentFinding $a ([datetime]$mail.ReceivedTime)
                            if ($f.Found) { $a.IsInvoice = $true }
                        }
                    }
                    $links = @()
                    $links = @(Get-InvoiceLinks $newBody $htmlBody)   # 添付があってもリンクも見る（請求書がリンクで届き、添付は別の書類のこともあるため）
                    if ($atts.Count -eq 0 -and $links.Count -eq 0 -and $warn.Count -eq 0) { continue }

                    # --- 基本情報 ---
                    $received  = [datetime]$mail.ReceivedTime
                    $senderAdr = Get-SenderSmtp $mail
                    $senderNm  = [string]$mail.SenderName
                    $vendor    = Get-Vendor $senderAdr
                    $spKeys    = @($Rules.SpecialProject.Keywords | Where-Object { $_ })
                    $isSpecial = ($spKeys.Count -gt 0) -and ((Test-ContainsAny "$subject $attNames $senderNm" $spKeys) -or (Test-ContainsAny $body $spKeys))
                    $isAuto    = Test-MatchAny $senderAdr $Rules.AutoMailSenderPatterns
                    $listed    = Find-ListedVendor $senderAdr $senderNm $body
                    $isWeak    = (-not $strong) -and -not ([string]$listed -like 'あり*')   # 本文だけで見つけ、業者一覧にもない差出人
                    $bankWord  = Find-FirstWord (ConvertTo-MatchText "$subject $body") @($Caution.BankChangeKeywords | ForEach-Object { ConvertTo-MatchText $_ })
                    if ($bankWord) { $warn += "振込先・口座の変更に関する記載（「$bankWord」）" }

                    # --- 対応段階（分類項目の確認者の数） ---
                    $copies = @()
                    $key = Get-MailKey $mail
                    if ($copyIndex.ContainsKey($key)) { $copies = @($copyIndex[$key]) }
                    $copy = $null
                    if ($copies.Count -gt 0) { $copy = $copies[0] }

                    $catText = [string]$mail.Categories
                    if ($copy -and $copy.Categories) { $catText = "$catText, $($copy.Categories)" }
                    $catList    = @($catText -split '\s*[,;、]\s*' | Where-Object { $_ })
                    $confirmers = @(Get-Confirmers $catText)
                    $hasDefect  = @($catList | Where-Object { $_ -eq [string]$Rules.DefectCategory }).Count -gt 0
                    $isExcluded = @($catList | Where-Object { @($Rules.ExcludeCategories) -contains $_ }).Count -gt 0
                    if ($confirmers.Count -ge 2) { $stage = '完了' } elseif ($confirmers.Count -eq 1) { $stage = '1人目済' } else { $stage = '未対応' }

                    # --- コピー ---
                    $copyJudge = '未'; $copyNote = ''; $copyMonth = 0
                    if ($copy) {
                        $spPat = [string]$Rules.SpecialProject.CopyFolderPattern
                        $isSpecialFolder = [bool]$spPat -and ($copy.FolderName -match $spPat)
                        if ($isSpecial -and $spPat) { $pat = $spPat } else { $pat = [string]$Rules.NormalCopyFolderPattern }
                        $m = [regex]::Match($copy.FolderName, $pat)
                        if ($m.Success -and (-not $spPat -or ($isSpecial -eq $isSpecialFolder))) {
                            $copyJudge = '済'
                            if ($m.Groups.Count -gt 1) { $copyMonth = ConvertTo-Int $m.Groups[1].Value }
                        } else {
                            $copyJudge = '要確認'
                            if ($isSpecial -and -not $isSpecialFolder) { $copyNote = "$spLabel の案件なのに通常の月分フォルダにコピー" }
                            elseif (-not $isSpecial -and $isSpecialFolder) { $copyNote = "$spLabel 以外なのに $spLabel 用フォルダにコピー" }
                            else { $copyNote = 'コピー先のフォルダ名が想定と違う' }
                        }
                        if ($copies.Count -gt 1) { $copyNote = Join-Notes @($copyNote, "コピーが $($copies.Count) 件ある") }
                    }

                    # --- 格納 ---
                    # 請求書がどう届いたか
                    #   attach … ファイル名か中身で請求書と分かった添付がある → そのファイルがすべて格納されているか
                    #   link   … 分からず、取得用のリンクがある → リンクの請求書（取引先名で推定）。添付のどれかが格納されていても済
                    #   any    … 分からず、リンクもない → 添付（PDF、なければ全部）のどれか1つが格納されているか
                    $invoiceAtts = @($atts | Where-Object { $_.IsInvoice })
                    if ($invoiceAtts.Count -gt 0) { $mode = 'attach'; $files = $invoiceAtts }
                    elseif ($links.Count -gt 0) { $mode = 'link'; $files = @($atts | Where-Object { $_.Kind -eq 'PDF' }) }
                    else {
                        $mode = 'any'
                        $files = @($atts | Where-Object { $_.Kind -eq 'PDF' })
                        if ($files.Count -eq 0) { $files = $atts }
                    }

                    # 請求月 = 請求書に書かれた日付の月（請求書のファイルを文字認識などで読む）
                    $invMonth = $null
                    $invDate = ''
                    $ignoredDate = ''
                    if ($mode -ne 'link' -and $Insp.Enabled) {
                        foreach ($a in $files) {
                            if ($a.Kind -eq 'ZIP') { continue }
                            if ([double]$a.Att.Size -gt [double]$Insp.MaxFileMB * 1MB) { continue }
                            $fi = Get-AttachmentFinding $a $received
                            if ($fi.Month) {
                                $invMonth = $fi.Month
                                if ($fi.Feat) { $invDate = [string](ConvertFrom-Features $fi.Feat).Date }
                                break
                            }
                            elseif ($fi.Feat -and -not $ignoredDate) { $ignoredDate = [string](ConvertFrom-Features $fi.Feat).Ignored }
                        }
                    }
                    # 請求書の日付と、メールの受信日が大きく離れていないか（既定は2か月以上）
                    $gapMonths = [int]$Caution.DateGapMonths
                    if ($invDate -and $gapMonths -gt 0) {
                        $idt = [datetime]::ParseExact($invDate, 'yyyy-MM-dd', $null)
                        if ($idt -le $received.Date.AddMonths(-$gapMonths) -or $idt -ge $received.Date.AddMonths($gapMonths)) {
                            $warn += "請求書の日付（$($idt.ToString('yyyy/MM/dd'))）が、受信日（$($received.ToString('yyyy/MM/dd'))）と $gapMonths か月以上離れている"
                        }
                    }
                    if ($invMonth) {
                        $months = @($invMonth)
                        $monthText = $invMonth.ToString('yyyy/MM')
                        $monthSource = '請求書の日付'
                        if ($copyMonth -ge 1 -and $copyMonth -ne $invMonth.Month -and -not $isSpecial) {
                            $copyNote = Join-Notes @($copyNote, "コピー先の「$copyMonth 月分」と請求書の日付の月（$($invMonth.Month)月）が違う")
                        }
                    } else {
                        # 日付を読み取れなければ推測：コピー先フォルダの月 → 件名の「○月分」 → 受信月と前月
                        $months = @(Get-BillingMonths $received "$subject $attNames")
                        if ($copyMonth -ge 1 -and $copyMonth -le 12) {
                            if ($copyMonth -gt $received.Month) { $cy = $received.Year - 1 } else { $cy = $received.Year }
                            $months = @((Get-Date -Year $cy -Month $copyMonth -Day 1).Date) + @($months | Where-Object { $_.Month -ne $copyMonth })
                        }
                        $monthSource = '推測（請求日の記載が見つからず）'
                        if ($mode -eq 'link') {
                            # リンクの請求書：メール本文に請求日などがあれば、その月を最初に探す
                            $md = Find-InvoiceDate "$subject`n$newBody" $received
                            if ($md) {
                                $mm = (Get-Date -Year $md.Year -Month $md.Month -Day 1).Date
                                $months = @($mm) + @($months | Where-Object { $_ -ne $mm })
                                $monthSource = 'メール本文の日付（＋推測）'
                            }
                        }
                        $monthText = (@($months | ForEach-Object { $_.ToString('yyyy/MM') }) -join '・')
                    }
                    $monthFolders = @(foreach ($mo in $months) { Find-MonthFolders $mo })
                    if ($isSpecial) { $searchFolders = @(Find-SpecialFolders $monthFolders) } else { $searchFolders = $monthFolders }

                    $storeJudge = '未'; $storeNote = ''; $storePaths = @(); $attDetail = @()
                    if ($searchFolders.Count -eq 0) {
                        if ($isSpecial -and $monthFolders.Count -gt 0) { $storeNote = "月フォルダの中に $spLabel 用フォルダがない" } else { $storeNote = "請求月（$monthText）のフォルダがない" }
                    }

                    $judges = @()
                    $vendorKeys = @(Get-VendorKeywords $vendor $senderNm)
                    foreach ($a in $files) {
                        $tmp = Save-AttTemp $a
                        $r = [pscustomobject]@{ Result = '未'; How = ''; Path = '' }
                        # ① 中身が完全に同じファイルを、格納場所全体から探す
                        $hit = Find-ExactAnywhere $tmp
                        $how = '中身が完全に一致'
                        $near = ''; $nearWhy = ''; $readInfo = ''; $noOcr = $false
                        # ② なければ、内容（登録番号・金額・日付）が同じPDFを探す
                        if (-not $hit -and $Storage.ContentMatch.Enabled -and $Insp.Enabled -and $a.Kind -ne 'ZIP' -and [double]$a.Att.Size -le [double]$Insp.MaxFileMB * 1MB) {
                            $fi = Get-AttachmentFinding $a $received
                            if ($fi.Feat) {
                                $readInfo = Format-Features $fi.Feat
                                $cm = Find-ContentMatch $fi.Feat (Get-ContentCandidates $months $vendorKeys)
                                if ($cm.Path) { $hit = $cm.Path; $how = '内容（登録番号・金額・日付）が一致' }
                                $near = $cm.Near; $nearWhy = $cm.NearWhy; $noOcr = $cm.NoOcr
                            }
                            elseif (($a.Kind -eq 'PDF' -or $a.Kind -eq '画像') -and -not (Initialize-Ocr)) { $noOcr = $true }
                        }
                        if ($hit) {
                            if ($searchFolders.Count -gt 0 -and (Test-InFolders $hit $searchFolders)) {
                                if ($how -like '中身*') { $r = [pscustomobject]@{ Result = '済'; How = $how; Path = $hit } }
                                else { $r = [pscustomobject]@{ Result = '済(内容一致)'; How = $how; Path = $hit } }
                            }
                            elseif ($invMonth) { $r = [pscustomobject]@{ Result = '要確認'; How = "$how。ただし請求書の日付の月（$monthText）とは別のフォルダにありました"; Path = $hit } }
                            else { $r = [pscustomobject]@{ Result = '済'; How = "$how（推測した月（$monthText）とは別のフォルダ）"; Path = $hit } }
                        }
                        elseif ($searchFolders.Count -gt 0) {
                            # ③ 同じ名前のファイルはあるか
                            $rn = Find-StoredFile $tmp $a.Name $searchFolders
                            if ($rn.Result -ne '未') { $r = $rn }
                        }
                        if ($r.Result -eq '未' -and $a.Kind -ne 'PDF' -and $searchFolders.Count -gt 0) {
                            # 画像・Excel などは PDF にして格納されることがある → 取引先名で推定
                            $r2 = Find-StoredByKeyword $vendorKeys $searchFolders
                            if ($r2.Result -like '済*') { $r = $r2 }
                        }
                        if ($r.Result -eq '未') {
                            # 見つからない → 似たファイルがあれば「要確認」にして場所を出す。なければ理由を書く
                            if ($near) {
                                $r = [pscustomobject]@{ Result = '要確認'; How = "似たファイルがあります（$nearWhy）。中身を見比べてください"; Path = $near }
                            } elseif ($searchFolders.Count -gt 0) {
                                $kv = Find-StoredByKeyword $vendorKeys $searchFolders
                                if ($kv.Result -like '済*') { $r = [pscustomobject]@{ Result = '要確認'; How = '請求月のフォルダに取引先名入りのファイルがあります。中身を見比べてください'; Path = $kv.Path } }
                            }
                            if ($r.Result -eq '未') {
                                if ($noOcr) { $r.How = '中身が同じファイルは見つかりませんでした（文字認識が使えないため、内容での照合はしていません）' }
                                elseif ($readInfo) { $r.How = '中身が同じファイルも、内容（登録番号・金額・日付）が同じPDFも見つかりませんでした' }
                                else { $r.How = '中身が同じファイルは見つかりませんでした（請求書の内容を読み取れなかったため、内容での照合はしていません）' }
                            }
                        }
                        if ($readInfo -and $r.Result -notlike '済*') { $r.How = Join-Notes @($r.How, "メールの請求書から読み取った内容：$readInfo") }
                        $judges += $r.Result
                        if ($a.IsInvoice) { $mark = '（請求書）' } else { $mark = '' }
                        $attDetail += ('{0}{1}：{2}' -f $a.Name, $mark, $r.Result)
                        if ($r.Path) { $storePaths += $r.Path }
                        if ($r.How) { $storeNote = Join-Notes @($storeNote, "$($a.Name)：$($r.How)") }
                    }

                    if ($mode -eq 'attach') {
                        if ($judges -contains '未') { $storeJudge = '未' }
                        elseif ($judges -contains '要確認') { $storeJudge = '要確認' }
                        elseif ($judges -contains '済(推定)') { $storeJudge = '済(推定)' }
                        elseif ($judges -contains '済(内容一致)') { $storeJudge = '済(内容一致)' }
                        else { $storeJudge = '済' }
                    }
                    elseif ($mode -eq 'link') {
                        # リンクで届いた請求書：ファイルがないので、メール本文の情報（金額・日付・取引先名）で格納場所のPDFを探す
                        $linkKeys = @(Get-LinkVendorKeys $subject $newBody $vendor $senderNm)
                        $mailFeat = Get-InvoiceFeatures "$subject`n$newBody" $received
                        $mfo = ConvertFrom-Features $mailFeat
                        $readMail = ''
                        if ($mfo.Amount -gt 0 -or $mfo.Regs.Count -gt 0) { $readMail = Format-Features $mailFeat }
                        $lr = [pscustomobject]@{ Result = '未'; How = ''; Path = '' }
                        if ($readMail -and $Storage.ContentMatch.Enabled) {
                            $cm = Find-ContentMatch $mailFeat (Get-ContentCandidates $months $linkKeys)
                            if ($cm.Path) {
                                $lr = [pscustomobject]@{ Result = '済(内容一致)'; How = 'メール本文の金額・日付などと一致するPDFあり'; Path = $cm.Path }
                            } elseif ($cm.Near) {
                                $nearName = ConvertTo-MatchText ([IO.Path]::GetFileName($cm.Near))
                                $keyNorm = @($linkKeys | ForEach-Object { ConvertTo-MatchText $_ } | Where-Object { $_ })
                                if ($cm.NearWhy -eq '金額が一致' -and $keyNorm.Count -gt 0 -and (Test-ContainsAny $nearName $keyNorm)) {
                                    $lr = [pscustomobject]@{ Result = '済(内容一致)'; How = 'メール本文の金額と、ファイル名の取引先名が一致するPDFあり'; Path = $cm.Near }
                                } else {
                                    $lr = [pscustomobject]@{ Result = '要確認'; How = "似たファイルがあります（$($cm.NearWhy)）。中身を見比べてください"; Path = $cm.Near }
                                }
                            } elseif ($cm.NoOcr) {
                                $readMail += '（文字認識が使えないため、格納場所のPDFとの照合はしていません）'
                            }
                        }
                        if ($lr.Result -eq '未' -and $Storage.ContentMatch.Enabled -and $Insp.Enabled) {
                            # 金額がなくても：PDFの中に取引先名があり、請求日がメールの受信日に近いもの
                            $vd = Find-VendorDocMatch $linkKeys (Get-ContentCandidates $months $linkKeys) $received
                            if ($vd) { $lr = [pscustomobject]@{ Result = '済(推定)'; How = "PDFの中に取引先名（$($vd.Key)）があり、請求日（$($vd.Date)）がメールの受信日に近い"; Path = $vd.Path } }
                        }
                        if ($lr.Result -eq '未' -and $searchFolders.Count -gt 0) {
                            # ファイル名に取引先名：メール受信後に保存 → 済(推定)、それより前だけ → 要確認
                            $kr = Find-LinkFileByName $linkKeys $searchFolders $received
                            if ($kr) { $lr = $kr }
                        }
                        if ($readMail) { $lr.How = Join-Notes @($lr.How, "メール本文から読み取った内容：$readMail") }
                        if ($lr.Result -eq '未') {
                            if ($linkKeys.Count -gt 0) { $lr.How = Join-Notes @($lr.How, "取引先名（$($linkKeys -join '・')）でも探しました") }
                            else { $lr.How = Join-Notes @($lr.How, '取引先名が分からないため名前では探せませんでした（業者一覧に載ると探せます）') }
                        }
                        if ($lr.Path) { $storePaths += $lr.Path }
                        # リンクから受け取る請求書は、ツールでは確かめきれないので格納は「要確認(リンク)」に固定し、候補を示す
                        $storeJudge = '要確認(リンク)'
                        $hint = 'リンクから受け取る請求書のため、格納はExplorerで確認してください'
                        if ($judges -contains '済' -or $judges -contains '済(内容一致)') { $hint = Join-Notes @($hint, '添付のPDFは格納場所にあります') }
                        if ($lr.Result -ne '未') { $hint = Join-Notes @($hint, "候補のファイルあり（$($lr.How)）") }
                        else { $hint = Join-Notes @($hint, '候補のファイルは見つかりませんでした（リンク先からダウンロードして格納が必要かもしれません）', $lr.How) }
                        $storeNote = Join-Notes @($storeNote, $hint)
                    }
                    else {
                        if ($judges -contains '済') { $storeJudge = '済' }
                        elseif ($judges -contains '済(内容一致)') { $storeJudge = '済(内容一致)' }
                        elseif ($judges -contains '済(推定)') { $storeJudge = '済(推定)' }
                        elseif ($judges -contains '要確認') { $storeJudge = '要確認' }
                        else { $storeJudge = '未' }
                        if ($files.Count -gt 1) { $storeNote = Join-Notes @($storeNote, 'どの添付が請求書か分からないため、どれか1つが格納されていれば「済」としています') }
                    }
                    if ($storeJudge -eq '未' -and $hasDefect) { $storeJudge = '不備(再発行待ち)' }
                    if (-not $invMonth -and $ignoredDate) {
                        $storeNote = Join-Notes @($storeNote, "請求書に書かれている日付（$($ignoredDate -replace '-', '/')）は、見出しがなく受信日と離れているため、請求日として使っていません")
                    }

                    # --- 振込先口座（これまでの請求書と同じか） ---
                    $acctText = ''; $acctChanged = $false; $relText = ''
                    if ($Config.AccountCheck.Enabled -and $Insp.Enabled) {
                        $cur = [pscustomobject]@{ Regs = @(); Amount = [long]0; Date = ''; Vendors = @(); Accounts = @(); AccountTexts = @() }
                        $featList = @()
                        foreach ($a in $files) {
                            if ($a.Kind -eq 'ZIP') { continue }
                            if ([double]$a.Att.Size -gt [double]$Insp.MaxFileMB * 1MB) { continue }
                            $fi = Get-AttachmentFinding $a $received
                            if ($fi.Feat) { $featList += [string]$fi.Feat }
                        }
                        $featList += [string](Get-InvoiceFeatures "$subject`n$newBody" $received)   # メール本文に書かれた口座も見る
                        foreach ($fs in $featList) {
                            if (-not $fs) { continue }
                            $fo = ConvertFrom-Features $fs
                            $cur.Regs    = @($cur.Regs + $fo.Regs | Select-Object -Unique)
                            $cur.Vendors = @($cur.Vendors + $fo.Vendors | Select-Object -Unique)
                            if (-not $cur.Date -and $fo.Date) { $cur.Date = $fo.Date }
                            if ($cur.Amount -le 0 -and $fo.Amount -gt 0) { $cur.Amount = $fo.Amount }
                            for ($i = 0; $i -lt $fo.Accounts.Count; $i++) {
                                if ($cur.Accounts -contains $fo.Accounts[$i]) { continue }
                                $cur.Accounts += $fo.Accounts[$i]
                                if ($i -lt $fo.AccountTexts.Count) { $cur.AccountTexts += $fo.AccountTexts[$i] } else { $cur.AccountTexts += $fo.Accounts[$i] }
                            }
                        }
                        if ($cur.Accounts.Count -gt 0) {
                            # 業者を見分ける会社名：請求書の中の会社名 ＋ 差出人が業者一覧にある場合の会社名 ＋ 件名・本文の会社名
                            $nameKeys = @($cur.Vendors)
                            $ctx = ConvertTo-MatchText "$subject $newBody $senderNm"
                            $adrLow = ([string]$senderAdr).ToLower()
                            foreach ($v in (Get-VendorList)) {
                                if (-not $v.Core -or $v.Core.Length -lt 2) { continue }
                                if (($v.Mails -contains $adrLow) -or ($v.Core.Length -ge 3 -and $ctx.Contains($v.Core))) { $nameKeys += $v.Core }
                            }
                            if ($vendor -and $vendor.FileKeywords) { $nameKeys += @($vendor.FileKeywords | ForEach-Object { ConvertTo-MatchText $_ }) }
                            $nameKeys = @($nameKeys | Where-Object { $_ } | Select-Object -Unique)

                            if ($cur.Regs.Count -eq 0 -and $nameKeys.Count -eq 0) {
                                $acctText = "照合なし（どの業者の請求書か特定できませんでした）。今回：$(@($cur.AccountTexts) -join '、')"
                            } else {
                                # 過去の請求書を読み取る（読み取り済みのものは読み直さない）
                                if (Initialize-Ocr) { foreach ($c in @(Get-AccountHistoryCandidates $received $nameKeys)) { [void](Get-StoredFeatures $c) } }
                                $skip = @($storePaths | ForEach-Object { ([string]$_) -split ' \| ' })
                                $ac = Test-AccountChange $cur $nameKeys $received $skip
                                if ($ac.Status -eq 'changed') {
                                    $acctChanged = $true
                                    $acctText = "確認が必要：これまでの請求書と違う口座（今回：$($ac.Now) ／ これまで：$($ac.Before)）。過去の請求書 $($ac.Count) 件と比較（$($ac.How)で照合）"
                                    $warn += "振込先口座がこれまでの請求書と違う（今回：$($ac.Now) ／ これまで：$($ac.Before)）"
                                    if ($ac.BeforeFile) { $acctText += "。これまでの口座の請求書（格納済み）：$($ac.BeforeFile)" }
                                    # これまでの口座で届いていたメールを探して、お互いにリンクする
                                    try {
                                        $mi = Get-MailIndex $sources ($since.AddMonths(0 - ([int]$Config.AccountCheck.HistoryMonths + 1)))
                                        $others = @(Find-OtherAccountMails $ns $mi $senderAdr $received $nameKeys $cur.Accounts $ac.KnownNumbers)
                                        $myId = [string]$mail.EntryID
                                        foreach ($om in $others) {
                                            if (-not $script:RowLinks.ContainsKey($myId)) { $script:RowLinks[$myId] = @() }
                                            $script:RowLinks[$myId] += [pscustomobject]@{ EntryID = $om.EntryID; StoreID = $om.StoreID; Label = (Get-MailLabel $om.Received $om.Subject) }
                                            $script:ReverseLinks.Add([pscustomobject]@{ Key = $om.Key; EntryID = $myId; StoreID = $mailStore; Label = (Get-MailLabel $received $subject) })
                                        }
                                        if ($others.Count -gt 0) { $relText = '口座の違うメール（これまでの口座）：' + ((@($others | ForEach-Object { Get-MailLabel $_.Received $_.Subject })) -join ' / ') }
                                        else { $relText = 'これまでの口座で届いたメールは見つかりませんでした' }
                                    } catch {
                                        if (Test-OutlookDisconnected $_) { throw }
                                        $relText = "口座の違うメールを探せませんでした（$($_.Exception.Message)）"
                                    }
                                }
                                elseif ($ac.Status -eq 'near') { $acctText = "口座番号が1文字だけ違う（文字認識の読み違いかもしれません。念のため請求書を確認）。今回：$($ac.Now) ／ これまで：$($ac.Before)" }
                                elseif ($ac.Status -eq 'added') { $acctText = "これまでの口座に加えて、初めての口座も載っている（参考）。今回：$($ac.Now) ／ これまで：$($ac.Before)" }
                                elseif ($ac.Status -eq 'same') { $acctText = "これまでと同じ（$($ac.Now)）。過去の請求書 $($ac.Count) 件と比較" }
                                else { $acctText = "過去の記録なし（今回：$($ac.Now)）。この業者の過去の請求書が見つからないか、口座を読み取れませんでした" }
                            }
                        }
                    }

                    # --- 返信・フラグ ---
                    if ($isAuto) { $replyJudge = '不要(自動メール)' }
                    elseif ($copy -and $copy.Replied) { $replyJudge = '済' }
                    elseif (Test-Replied $mail) { $replyJudge = '済(コピー元で返信)' }
                    else { $replyJudge = '未' }
                    if ($copy) { $copyFlag = $copy.FlagText } else { $copyFlag = '-' }
                    $srcFlag = Get-FlagText $mail

                    # --- やること・結果 ---
                    $todo = @()
                    if ($stage -eq '未対応') {
                        $todo += '1人目の確認待ち'
                    } else {
                        if ($copyJudge -ne '済') { $todo += "コピー($copyJudge)" }
                        if ($storeJudge -eq '要確認(リンク)') { if ($stage -eq '1人目済') { $todo += '格納をExplorerで確認（リンクの請求書）' } }
                        elseif ($storeJudge -notlike '済*' -and $storeJudge -notlike '不備*') { $todo += "格納($storeJudge)" }
                        if ($replyJudge -eq '未') { $todo += '受領返信' }
                        if ($copy) {
                            if ($stage -eq '1人目済' -and $copyFlag -eq 'なし') { $todo += 'コピー先を赤旗に' }
                            if ($stage -eq '完了' -and $copyFlag -ne '完了') { $todo += 'コピー先のフラグを完了に' }
                        }
                        if ($stage -eq '1人目済' -and @($todo | Where-Object { $_ -ne '格納をExplorerで確認（リンクの請求書）' }).Count -eq 0) { $todo += '2人目の確認待ち' }
                    }

                    if ($isExcluded) { $result = '対象外'; $todo = @() }
                    elseif ($warn.Count -gt 0) { $result = '確認が必要' }
                    elseif ($isWeak -and $stage -eq '未対応') {
                        $result = '請求書か要確認'
                        $todo = @('メールを開いて請求書か確認（請求書でなければ分類項目「対象外」を付ける）')
                    }
                    elseif ($stage -eq '完了' -and $todo.Count -eq 0) { $result = 'OK' }
                    elseif ($stage -ne '未対応' -and @($todo | Where-Object { $_ -ne '2人目の確認待ち' -and $_ -ne '格納をExplorerで確認（リンクの請求書）' }).Count -gt 0) { $result = '漏れあり' }
                    else { $result = '対応待ち' }

                    # --- 一覧に追加 ---
                    $row = New-Row
                    $row['結果']           = $result
                    $row['やること']       = ($todo -join ' / ')
                    $row['受信日時']       = $received.ToString('yyyy/MM/dd HH:mm')
                    $row['請求月']         = "$monthText（$monthSource）"
                    if ($vendor) { $row['取引先'] = [string]$vendor.Name } else { $row['取引先'] = $senderNm }
                    $row['業者一覧']       = $listed
                    $row['件名']           = $subject
                    $row['差出人']         = $senderNm
                    $row['差出人アドレス'] = $senderAdr
                    $row['対応段階']       = $stage
                    $row['確認者']         = ($confirmers -join ',')
                    if ($hasDefect) { $row['不備'] = '○' }
                    if ($isSpecial) { $row['特定案件'] = '○' }
                    $kinds = @(@($atts | ForEach-Object { $_.Kind }) | Select-Object -Unique)
                    if ($links.Count -gt 0) { $kinds += 'リンク' }
                    if ($kinds.Count -gt 0) { $row['種別'] = ($kinds -join '+') } else { $row['種別'] = '危険な添付のみ' }
                    $row['検出根拠']       = ($reasons -join ' / ')
                    $row['確認する点']           = ($warn -join ' / ')
                    $row['振込先口座']     = $acctText
                    $row['関連メール']     = $relText
                    $row['コピー']         = $copyJudge
                    if ($copy) { $row['コピー先'] = $copy.FolderPath }
                    $row['格納']           = $storeJudge
                    $row['格納ファイル']   = ((@($storePaths) | Select-Object -Unique) -join ' | ')
                    $row['探したフォルダ'] = ($searchFolders -join ' | ')
                    $row['返信']           = $replyJudge
                    $row['コピー先フラグ'] = $copyFlag
                    $row['コピー元フラグ'] = $srcFlag
                    $row['添付ファイル']   = ($attDetail -join ' | ')
                    $row['リンク先']       = ((@($links | ForEach-Object { Get-UrlHost $_ } | Where-Object { $_ } | ForEach-Object { ConvertTo-Defanged $_ }) | Select-Object -Unique) -join ' ')
                    $row['備考']           = (Join-Notes (@($copyNote, $storeNote) + $notes))
                    $row['Outlookフォルダ'] = $mailFolder
                    $row['EntryID'] = [string]$mail.EntryID
                    $row['StoreID'] = $mailStore
                    $results.Add([pscustomobject]$row)
                }
                catch {
                    if (Test-OutlookDisconnected $_) { throw }   # Outlook との接続切れ → 全体を止めて、ここまでの結果を保存
                    # このメールは確認できなかった → 一覧に「エラー」として残して次へ
                    $errorCount++
                    $row = New-Row
                    try { $row['受信日時'] = ([datetime]$mail.ReceivedTime).ToString('yyyy/MM/dd HH:mm') } catch { }
                    try { $row['差出人'] = [string]$mail.SenderName; $row['取引先'] = [string]$mail.SenderName } catch { }
                    try { $row['件名'] = [string]$mail.Subject } catch { }
                    $row['結果'] = 'エラー'
                    $row['やること'] = 'このメールは直接確認してください'
                    $row['備考'] = [string]$_.Exception.Message
                    $row['Outlookフォルダ'] = $mailFolder
                    try { $row['EntryID'] = [string]$mail.EntryID; $row['StoreID'] = $mailStore } catch { }
                    $results.Add([pscustomobject]$row)
                }
                finally {
                    # Outlook の負担を減らすため、読み終わったメールはすぐ手放す
                    foreach ($a in @($atts)) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($a.Att) } catch { } }
                    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) } catch { }
                    if (($mailCount % 50) -eq 0) { [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
                }
            }
    }
}
catch {
    if (Test-OutlookDisconnected $_) { $fatal = 'Outlook との接続が途中で切れました（Outlook が閉じた、または固まって再起動した可能性があります）。' }
    else { $fatal = "途中で止まりました: $($_.Exception.Message)" }
}
finally {
    Write-Progress -Activity 'メールを確認中' -Completed
    try { $script:InspectCache | ConvertTo-Json -Compress | Set-Content -LiteralPath $script:InspectCachePath -Encoding UTF8 } catch { }
    Remove-Item -LiteralPath $TempDir -Recurse -Force -ErrorAction SilentlyContinue
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ns) } catch { }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) } catch { }
}

# ---------------------------------------------------------------------------
# 結果の保存（既定はひとつ上の「結果」フォルダ）
# ---------------------------------------------------------------------------
$outDir = [string]$Config.Report.OutputFolder
if ([string]::IsNullOrWhiteSpace($outDir)) { $outDir = Join-Path (Split-Path $ScriptDir -Parent) '結果' }
elseif (-not [IO.Path]::IsPathRooted($outDir)) { $outDir = [IO.Path]::GetFullPath((Join-Path $ScriptDir $outDir)) }
if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }
$stamp    = (Get-Date).ToString('yyyyMMdd_HHmmss')
$csvPath  = Join-Path $outDir ("請求書メールチェック_$stamp.csv")
$htmlPath = Join-Path $outDir ("請求書メールチェック_$stamp.html")

# 古い結果を削除（このツールが作ったファイルだけ）
$keep = [int]$Config.Report.KeepDays
if ($keep -gt 0) {
    $limit = (Get-Date).AddDays(-$keep)
    Get-ChildItem -LiteralPath $outDir -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match '^(請求書メールチェック_\d{8}_\d{6}\.(csv|html)|環境チェック結果_\d{8}_\d{6}\.txt)$' -and $_.LastWriteTime -lt $limit } |
        Remove-Item -Force -ErrorAction SilentlyContinue
}

# 結果のグループ（並び順・色・説明）
$Groups = [ordered]@{
    '確認が必要' = @{ Rank = 0; Css = 'g-alert'; Desc = '振込先口座がこれまでと違う、請求書の日付が受信日と大きく離れている、振込先変更の記載がある、危険な添付がある' }
    '漏れあり' = @{ Rank = 1; Css = 'g-miss';  Desc = '確認済みなのに、コピー・格納・返信・フラグのどれかが足りない' }
    'エラー'   = @{ Rank = 2; Css = 'g-error'; Desc = 'ツールで確認できなかった。メールを直接確認' }
    '請求書か要確認' = @{ Rank = 3; Css = 'g-maybe'; Desc = '本文にだけ「請求書」などがあり、差出人も業者一覧にない。請求書かどうかメールを開いて確認' }
    '対応待ち' = @{ Rank = 4; Css = 'g-wait';  Desc = '1人目・2人目の確認待ち（いつもどおり対応）' }
    'OK'       = @{ Rank = 5; Css = 'g-ok';    Desc = '2人の確認が済み、すべて揃っている' }
    '対象外'   = @{ Rank = 6; Css = 'g-skip';  Desc = '分類項目「対象外」が付いている' }
}
# 口座の違う相手のメールが今回の一覧にあれば、そちらにも「確認する点」とリンクを付ける
foreach ($rl in $script:ReverseLinks) {
    foreach ($row in $results) {
        $rowKey = ([string]$row.差出人アドレス).ToLower() + '|' + [string]$row.受信日時 + '|' + [string]$row.件名
        if ($rowKey -ne $rl.Key) { continue }
        $rid = [string]$row.EntryID
        if (-not $rid) { continue }
        if (-not $script:RowLinks.ContainsKey($rid)) { $script:RowLinks[$rid] = @() }
        if (@($script:RowLinks[$rid] | Where-Object { $_.EntryID -eq $rl.EntryID }).Count -gt 0) { continue }
        $script:RowLinks[$rid] += [pscustomobject]@{ EntryID = $rl.EntryID; StoreID = $rl.StoreID; Label = $rl.Label }
        $point = '同じ業者から、振込先口座の違う請求書が別のメールで届いている'
        if (([string]$row.確認する点).IndexOf($point) -lt 0) { $row.確認する点 = Join-Notes @([string]$row.確認する点, $point) }
        $row.関連メール = Join-Notes @([string]$row.関連メール, ('口座の違うメール：' + $rl.Label))
        if (@('対象外', 'エラー') -notcontains [string]$row.結果) { $row.結果 = '確認が必要' }
    }
}
$sorted = @($results | Sort-Object @{ Expression = { $Groups[[string]$_.結果].Rank } }, @{ Expression = { $_.受信日時 }; Descending = $true })

$enc = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }
$sorted | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding $enc

# --- 結果の画面（HTML）。メールの文字はすべて無害化して埋め込む ---
function ConvertTo-HtmlText { param($s) return [System.Net.WebUtility]::HtmlEncode([string]$s) }
function Get-ChipState {
    param([string]$Kind, [string]$Value, [string]$Stage)
    $pending = ($Stage -eq '未対応')
    if ($Kind -eq 'copy')  { if ($Value -eq '済') { return 'ok' }; if ($Value -eq '要確認') { return 'warn' }; if ($pending) { return 'none' }; return 'bad' }
    if ($Kind -eq 'store') { if ($Value -like '済*') { return 'ok' }; if ($Value -like '不備*' -or $Value -like '要確認*') { return 'warn' }; if ($pending) { return 'none' }; return 'bad' }
    if ($Kind -eq 'reply') { if ($Value -like '済*') { return 'ok' }; if ($Value -like '不要*' -or $pending) { return 'none' }; return 'bad' }
    if ($Stage -eq '1人目済') { if ($Value -eq 'なし' -or $Value -eq '-') { return 'bad' }; return 'ok' }
    if ($Stage -eq '完了') { if ($Value -eq '完了') { return 'ok' }; return 'bad' }
    return 'none'
}
function New-Chip {
    param([string]$Label, [string]$Value, [string]$State)
    return "<span class=""chip $State""><b>$(ConvertTo-HtmlText $Label)</b>$(ConvertTo-HtmlText $Value)</span>"
}

$counts = @{}
foreach ($g in $Groups.Keys) { $counts[$g] = 0 }
foreach ($r in $sorted) { if ($counts.ContainsKey([string]$r.結果)) { $counts[[string]$r.結果]++ } }
$todoCount = $counts['確認が必要'] + $counts['漏れあり'] + $counts['エラー'] + $counts['請求書か要確認'] + $counts['対応待ち']
# 保管が未のもの：確認の段階に関係なく、請求書のファイルが格納されていない（済・不備以外）もの
function Test-StoreMissing {
    param($Row)
    if (@('対象外', 'エラー', '請求書か要確認') -contains [string]$Row.結果) { return $false }
    $v = [string]$Row.格納
    return -not ($v -like '済*' -or $v -like '不備*' -or $v -eq '要確認(リンク)')
}
$storeMissingCount = @($sorted | Where-Object { Test-StoreMissing $_ }).Count
# 業者一覧にない業者から届いた請求書メール（対象外・エラーは除く）
function Test-NotListed {
    param($Row)
    if (@('対象外', 'エラー', '請求書か要確認') -contains [string]$Row.結果) { return $false }
    return ([string]$Row.業者一覧 -eq 'なし')
}
$notListedCount = @($sorted | Where-Object { Test-NotListed $_ }).Count

$sb = New-Object System.Text.StringBuilder
[void]$sb.Append(@'
<!doctype html>
<html lang="ja"><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>請求書メールチェック結果</title>
<style>
:root{--bg:#f5f6f8;--card:#fff;--ink:#1d2330;--sub:#5d6473;--line:#dde1e7;
--alert:#c62828;--miss:#e65100;--warn:#b88a00;--error:#6a1b9a;--wait:#546e7a;--ok:#2e7d32;--skip:#8a8f98}
@media (prefers-color-scheme:dark){:root{--bg:#15181e;--card:#1f242c;--ink:#e8eaee;--sub:#a3a9b5;--line:#343a45}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.6 "Yu Gothic UI","Meiryo",sans-serif}
header{background:var(--card);border-bottom:1px solid var(--line);padding:16px 20px}
h1{margin:0 0 4px;font-size:20px}.meta{color:var(--sub);font-size:13px}
main{max-width:1100px;margin:0 auto;padding:16px}
.notice{border-left:4px solid var(--alert);background:var(--card);padding:10px 14px;margin:0 0 12px;border-radius:6px}
.cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:10px;margin-bottom:12px}
.card{border:2px solid transparent;background:var(--card);border-radius:10px;padding:10px 12px;text-align:left;cursor:pointer;color:var(--ink);font:inherit}
.card .n{display:block;font-size:26px;font-weight:700;line-height:1.2;color:var(--c)}.card .l{font-weight:700}
.card .d{display:block;color:var(--sub);font-size:12px;line-height:1.4;margin-top:2px}.card.active{border-color:var(--ink)}
.toolbar{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin:6px 0 12px}
.toolbar input{flex:1;min-width:200px;padding:8px 10px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--ink);font:inherit}
.count{color:var(--sub);font-size:13px}
.item{background:var(--card);border-radius:10px;border-left:6px solid var(--c);padding:12px 14px;margin-bottom:10px}
.top{display:flex;gap:10px;align-items:center;flex-wrap:wrap;font-size:13px;color:var(--sub)}
.badge{color:#fff;background:var(--c);border-radius:999px;padding:1px 10px;font-weight:700;font-size:13px}
.item h3{margin:6px 0 0;font-size:16px}.subject{margin:2px 0 6px;color:var(--sub);word-break:break-all}
.todo{margin:6px 0;padding:6px 10px;border-radius:6px;background:rgba(127,127,127,.12);font-weight:600}
.caution{color:var(--alert);font-weight:700;margin:6px 0}
.open{display:inline-block;margin-left:8px;padding:0 10px;border:1px solid var(--line);border-radius:6px;font-size:13px;color:var(--ink);text-decoration:none;background:var(--bg);white-space:nowrap}
.open:hover{border-color:var(--ink)}
.chips{display:flex;gap:6px;flex-wrap:wrap;margin-top:6px}
.chip{border:1px solid var(--line);border-radius:6px;padding:1px 8px;font-size:13px}.chip b{font-weight:400;color:var(--sub);margin-right:6px}
.chip.ok{border-color:var(--ok);color:var(--ok)}.chip.bad{border-color:var(--miss);color:var(--miss);font-weight:700}
.chip.warn{border-color:var(--warn);color:var(--warn)}.chip.none{color:var(--sub)}
details{margin-top:8px}summary{cursor:pointer;color:var(--sub);font-size:13px}
dl{display:grid;grid-template-columns:130px 1fr;gap:4px 12px;margin:8px 0 0;font-size:13px}dt{color:var(--sub)}dd{margin:0;word-break:break-all}
.g-maybe{--c:var(--warn)}.g-alert{--c:var(--alert)}.g-miss{--c:var(--miss)}.g-error{--c:var(--error)}.g-wait{--c:var(--wait)}.g-ok{--c:var(--ok)}.g-skip{--c:var(--skip)}
.legend{background:var(--card);border-radius:10px;padding:12px 16px;margin-top:20px;font-size:14px}
.legend table{border-collapse:collapse;width:100%}.legend td{border-top:1px solid var(--line);padding:6px 8px;vertical-align:top}
#empty{color:var(--sub);text-align:center;padding:30px}a{color:inherit}
@media print{.toolbar,.cards,summary{display:none}.item{break-inside:avoid}}
@media (max-width:600px){dl{grid-template-columns:1fr}}
</style></head><body>
'@)

$runAt  = (Get-Date).ToString('yyyy/MM/dd HH:mm')
$period = "$scopeText の直近 $DaysBack 日（$($since.ToString('yyyy/MM/dd')) ～）のメール"
[void]$sb.Append("<header><h1>請求書メールチェック結果</h1><div class=""meta"">実行：$(ConvertTo-HtmlText $runAt)　／　対象：$(ConvertTo-HtmlText $period)　／　確認したメール：$mailCount 件　／　請求書メール：$($sorted.Count) 件　／　<a href=""../使い方ガイド.html"">使い方ガイド</a></div></header><main>")
if ($script:VendorListNote) { [void]$sb.Append("<div class=""notice"">$(ConvertTo-HtmlText $script:VendorListNote)</div>") }
if ($fatal) { [void]$sb.Append("<div class=""notice""><b>途中で止まりました。</b>$(ConvertTo-HtmlText $fatal) この結果は、止まるまでに確認できた $mailCount 件分です。Outlook を開いたまま、もう一度実行してください。</div>") }
if ($script:OcrSkipped -gt 0) { [void]$sb.Append("<div class=""notice"">文字認識を使えなかったため、添付 $($script:OcrSkipped) 件（PDF・画像）の中身を確認できませんでした（$(ConvertTo-HtmlText $script:OcrNote)）。</div>") }
if ($counts['確認が必要'] -gt 0) { [void]$sb.Append("<div class=""notice""><b>確認が必要なメールが $($counts['確認が必要']) 件あります。</b></div>") }

[void]$sb.Append('<div class="cards">')
[void]$sb.Append("<button class=""card g-wait"" data-filter=""todo""><span class=""n"">$todoCount</span><span class=""l"">対応が必要なもの</span><span class=""d"">OK・対象外以外のすべて</span></button>")
if ((Get-VendorList).Count -gt 0) {
    [void]$sb.Append("<button class=""card g-alert"" data-filter=""notlisted""><span class=""n"">$notListedCount</span><span class=""l"">一覧にない業者</span><span class=""d"">業者一覧にない差出人から届いた請求書メール</span></button>")
}
[void]$sb.Append("<button class=""card g-miss"" data-filter=""store""><span class=""n"">$storeMissingCount</span><span class=""l"">保管が未のもの</span><span class=""d"">確認の段階に関係なく、請求書のファイルが既定の場所に見つからない</span></button>")
foreach ($g in $Groups.Keys) {
    [void]$sb.Append("<button class=""card $($Groups[$g].Css)"" data-filter=""$(ConvertTo-HtmlText $g)""><span class=""n"">$($counts[$g])</span><span class=""l"">$(ConvertTo-HtmlText $g)</span><span class=""d"">$(ConvertTo-HtmlText $Groups[$g].Desc)</span></button>")
}
[void]$sb.Append("<button class=""card g-skip"" data-filter=""all""><span class=""n"">$($sorted.Count)</span><span class=""l"">すべて</span><span class=""d"">見つかった請求書メール全部</span></button>")
[void]$sb.Append('</div><div class="toolbar"><input id="q" type="search" placeholder="取引先名・件名などで絞り込み"><span class="count" id="count"></span></div>')

foreach ($r in $sorted) {
    $g = [string]$r.結果
    $css = if ($Groups.Contains($g)) { $Groups[$g].Css } else { 'g-skip' }
    if ($r.確認者) { $stageText = "$($r.対応段階)（$($r.確認者)）" } else { $stageText = $r.対応段階 }
    if (Test-StoreMissing $r) { $sm = '1' } else { $sm = '0' }
    if (Test-NotListed $r) { $nl = '1' } else { $nl = '0' }
    [void]$sb.Append("<article class=""item $css"" data-group=""$(ConvertTo-HtmlText $g)"" data-store=""$sm"" data-notlisted=""$nl"">")
    [void]$sb.Append("<div class=""top""><span class=""badge"">$(ConvertTo-HtmlText $g)</span><span>$(ConvertTo-HtmlText $r.受信日時)</span><span>$(ConvertTo-HtmlText $stageText)</span>")
    if ($r.特定案件) { [void]$sb.Append("<span>$(ConvertTo-HtmlText $spLabel)</span>") }
    if ($r.不備) { [void]$sb.Append('<span>不備</span>') }
    if ($r.種別) { [void]$sb.Append("<span>$(ConvertTo-HtmlText $r.種別)</span>") }
    if ($nl -eq '1') { [void]$sb.Append('<span style="color:var(--alert);font-weight:700">一覧にない業者</span>') }
    $openLink = ''
    if ([string]$r.EntryID -match '^[0-9A-Fa-f]{20,}$') {
        $href = 'invoicecheck-mail:' + [string]$r.EntryID
        if ([string]$r.StoreID -match '^[0-9A-Fa-f]{20,}$') { $href += '?store=' + [string]$r.StoreID }
        $openLink = " <a class=""open"" href=""$(ConvertTo-HtmlText $href)"">Outlookで開く</a>"
    }
    [void]$sb.Append("</div><h3>$(ConvertTo-HtmlText $r.取引先)</h3><p class=""subject"">$(ConvertTo-HtmlText $r.件名)$openLink</p>")
    if ($r.やること) { [void]$sb.Append("<p class=""todo"">やること：$(ConvertTo-HtmlText $r.やること)</p>") }
    if ($r.確認する点) { [void]$sb.Append("<p class=""caution"">確認する点：$(ConvertTo-HtmlText $r.確認する点)</p>") }
    $rid = [string]$r.EntryID
    if ($rid -and $script:RowLinks.ContainsKey($rid)) {
        $linkHtml = ''
        foreach ($lk in @($script:RowLinks[$rid])) {
            if ([string]$lk.EntryID -notmatch '^[0-9A-Fa-f]{20,}$') { continue }
            $lhref = 'invoicecheck-mail:' + [string]$lk.EntryID
            if ([string]$lk.StoreID -match '^[0-9A-Fa-f]{20,}$') { $lhref += '?store=' + [string]$lk.StoreID }
            $linkHtml += " <a class=""open"" href=""$(ConvertTo-HtmlText $lhref)"">$(ConvertTo-HtmlText $lk.Label)</a>"
        }
        if ($linkHtml) { [void]$sb.Append("<p class=""caution"">口座の違うメール：$linkHtml</p>") }
    }
    elseif ($r.関連メール) { [void]$sb.Append("<p class=""caution"" style=""font-weight:400"">$(ConvertTo-HtmlText $r.関連メール)</p>") }
    if ($g -ne '対象外' -and $g -ne 'エラー') {
        [void]$sb.Append('<div class="chips">')
        [void]$sb.Append((New-Chip 'コピー' $r.コピー (Get-ChipState 'copy' $r.コピー $r.対応段階)))
        [void]$sb.Append((New-Chip '格納' $r.格納 (Get-ChipState 'store' $r.格納 $r.対応段階)))
        [void]$sb.Append((New-Chip '受領返信' $r.返信 (Get-ChipState 'reply' $r.返信 $r.対応段階)))
        [void]$sb.Append((New-Chip 'コピー先フラグ' $r.コピー先フラグ (Get-ChipState 'flag' $r.コピー先フラグ $r.対応段階)))
        [void]$sb.Append('</div>')
    }
    [void]$sb.Append('<details><summary>詳しく見る</summary><dl>')
    foreach ($c in @('請求月', '業者一覧', '振込先口座', '差出人', '差出人アドレス', '検出根拠', 'コピー先', '格納ファイル', '探したフォルダ', 'コピー元フラグ', '添付ファイル', 'リンク先', '備考', 'Outlookフォルダ')) {
        $v = [string]$r.$c
        if ($v) { [void]$sb.Append("<dt>$(ConvertTo-HtmlText $c)</dt><dd>$(ConvertTo-HtmlText $v)</dd>") }
    }
    [void]$sb.Append('</dl></details></article>')
}
[void]$sb.Append('<p id="empty" hidden>表示するメールはありません。</p>')
[void]$sb.Append('<section class="legend"><h2 style="font-size:16px;margin:0 0 6px">結果の意味とやること</h2><table>')
foreach ($g in $Groups.Keys) { [void]$sb.Append("<tr><td class=""$($Groups[$g].Css)""><span class=""badge"">$(ConvertTo-HtmlText $g)</span></td><td>$(ConvertTo-HtmlText $Groups[$g].Desc)</td></tr>") }
[void]$sb.Append('</table><p style="color:var(--sub);font-size:13px;margin:8px 0 0">「Outlookで開く」を押すと、そのメールが Outlook で開きます（最初に「3_メールを開くリンクの準備.bat」を1回実行してください）。各項目の色：緑＝できている／橙＝足りない／黄＝要確認／灰＝まだ不要。リンクのURLは安全のため載せていません（リンク先はドメインのみ）。</p></section>')
[void]$sb.Append(@'
</main>
<script>
(function(){
  var items=[].slice.call(document.querySelectorAll('.item'));
  var btns=[].slice.call(document.querySelectorAll('[data-filter]'));
  var q=document.getElementById('q'), cur='todo';
  var todo=['確認が必要','漏れあり','エラー','請求書か要確認','対応待ち'];
  function apply(){
    var t=q.value.trim().toLowerCase(), n=0;
    items.forEach(function(it){
      var g=it.getAttribute('data-group');
      var okF = cur==='all' || (cur==='todo' ? todo.indexOf(g)>=0 : (cur==='store' ? it.getAttribute('data-store')==='1' : (cur==='notlisted' ? it.getAttribute('data-notlisted')==='1' : g===cur)));
      var okT = !t || it.textContent.toLowerCase().indexOf(t)>=0;
      it.hidden = !(okF && okT); if(!it.hidden) n++;
    });
    document.getElementById('count').textContent = n + ' 件を表示中';
    btns.forEach(function(b){ b.classList.toggle('active', b.getAttribute('data-filter')===cur); });
    document.getElementById('empty').hidden = n>0;
  }
  btns.forEach(function(b){ b.addEventListener('click', function(){ cur=b.getAttribute('data-filter'); apply(); }); });
  q.addEventListener('input', apply);
  apply();
})();
</script>
</body></html>
'@)
[System.IO.File]::WriteAllText($htmlPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))

# --- 画面のまとめ ---
Write-Host ''
Write-Host '================ 結果 ================'
Write-Host ('確認したメール : {0} 件' -f $mailCount)
Write-Host ('請求書メール   : {0} 件' -f $sorted.Count)
foreach ($g in $Groups.Keys) {
    if ($counts[$g] -eq 0) { continue }
    $color = 'Gray'
    if ($g -eq '確認が必要') { $color = 'Red' } elseif ($g -eq '漏れあり' -or $g -eq '請求書か要確認') { $color = 'Yellow' } elseif ($g -eq 'エラー') { $color = 'Magenta' } elseif ($g -eq 'OK') { $color = 'Green' }
    Write-Host ('  {0} : {1} 件' -f $g, $counts[$g]) -ForegroundColor $color
}
if ((Get-VendorList).Count -gt 0) { Write-Host ('  （一覧にない業者 : {0} 件）' -f $notListedCount) -ForegroundColor $(if ($notListedCount) { 'Yellow' } else { 'Gray' }) }
if ($script:VendorListNote) { Write-Host ('※ ' + $script:VendorListNote) -ForegroundColor Yellow }
Write-Host ('  （保管が未のもの : {0} 件）' -f $storeMissingCount) -ForegroundColor $(if ($storeMissingCount) { 'Yellow' } else { 'Gray' })
if ($fatal) {
    Write-Host ''
    Write-Host "※ $fatal" -ForegroundColor Red
    Write-Host "  この結果は、止まるまでに確認できた $mailCount 件分です。Outlook を開いたまま、もう一度実行してください。" -ForegroundColor Red
}
if ($script:OcrSkipped -gt 0) { Write-Host ("※ 文字認識を使えなかったため、添付 $($script:OcrSkipped) 件（PDF・画像）の中身を確認できませんでした: " + $script:OcrNote) -ForegroundColor Yellow }
if ($script:ContentOcrCount -gt 0) { Write-Host "（格納場所のPDF $($script:ContentOcrCount) 件を文字認識しました。結果は記録したので、次回からは速くなります）" }
Write-Host ''
Write-Host "結果の画面 : $htmlPath"
Write-Host "Excel 用   : $csvPath"
if ($Config.Report.OpenReport) {
    Write-Host '結果の画面をブラウザで開きます...'
    try { Start-Process -FilePath $htmlPath } catch { Write-Host '自動で開けませんでした。上の「結果の画面」のファイルをダブルクリックしてください。' -ForegroundColor Yellow }
}
