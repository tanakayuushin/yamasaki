<#
.SYNOPSIS
  請求メール処理（シンプル版）

.DESCRIPTION
  フロー：
    過去1か月のメールを1通ずつ見る
      ① 件名か本文に「請求」がある？                      いいえ → 次のメール
      ② PDF か画像の添付がある？（ZIP の中の PDF・画像も含む）  いいえ → 次のメール
      ③ 本文か、添付の中（文字認識）に「請求書」がある？    いいえ → 次のメール
      → 請求メール処理
           ・メールをコピー先の「○月分」フォルダへコピー
           ・添付（PDF・画像）を 格納先\<年>\<月> へ保存
           ・しるしの分類項目を付ける
         月 ＝ 請求書に書かれた日付の月（読み取れなければ受信した月）

  先に「予定の一覧」を表示し、yes と入力したときだけ実際にコピー・保存・分類を行う。
  すでにしるしが付いたメール、スキップする言葉を含むメールは処理しない。
  Windows PowerShell 5.1 と、デスクトップ版（従来の）Outlook が必要。
#>
[CmdletBinding()]
param([string]$ConfigPath = '')

$ErrorActionPreference = 'Stop'

$ScriptDir = $PSScriptRoot
if (-not $ScriptDir -and $MyInvocation.MyCommand.Definition) { $ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition }
if (-not $ScriptDir) { $ScriptDir = (Get-Location).Path }
if (-not $ConfigPath) { $ConfigPath = Join-Path $ScriptDir 'config.json' }
if (-not (Test-Path -LiteralPath $ConfigPath)) {
    throw "設定ファイルが見つかりません: $ConfigPath（config.sample.json をコピーして config.json を作ってください）"
}
$Config = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
$Olk  = $Config.Outlook
$Flow = $Config.Flow
# 格納するファイル名に付ける月の書き方（{M} {MM} {yyyy} が使える。空にすると月を付けない。設定になければ「{M}月分」）
$FileNameMonth = ''
if ($null -ne $Config.Storage -and $null -ne $Config.Storage.FileNameMonth) { $FileNameMonth = [string]$Config.Storage.FileNameMonth }
$Sto  = $Config.Storage

$PR_INTERNET_MESSAGE_ID = 'http://schemas.microsoft.com/mapi/proptag/0x1035001F'
$PR_ATTACH_CONTENT_ID   = 'http://schemas.microsoft.com/mapi/proptag/0x3712001F'
$PR_ATTACHMENT_HIDDEN   = 'http://schemas.microsoft.com/mapi/proptag/0x7FFE000B'
$ImageExts = @('.jpg', '.jpeg', '.png', '.tif', '.tiff', '.bmp', '.gif')

$TempDir = Join-Path ([IO.Path]::GetTempPath()) ('invoice-flow-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $TempDir -Force | Out-Null

$script:OcrReady = $null
$script:OcrNote  = ''
$script:LastIgnoredDate = ''

# ---------------------------------------------------------------------------
# 部品（文字の照合・文字認識・請求書の日付・Outlook の読み取り）
# ---------------------------------------------------------------------------
function Test-ContainsAny {
    param([string]$Text, [object[]]$Words)
    if ([string]::IsNullOrEmpty($Text) -or -not $Words) { return $false }
    foreach ($w in $Words) {
        if ($w -and $Text.IndexOf([string]$w, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
    }
    return $false
}

# かかった時間の表示用（始めた時刻と、秒数を「3 分 12 秒」の形にする関数）
$script:StartTime = Get-Date
function Format-Elapsed {
    param([double]$Seconds)
    $sec = [int][Math]::Floor([Math]::Max(0, $Seconds))
    if ($sec -lt 60) { return ([string]$sec + ' 秒') }
    $min = [int][Math]::Floor($sec / 60)
    if ($min -lt 60) { return ('{0} 分 {1} 秒' -f $min, ($sec % 60)) }
    return ('{0} 時間 {1} 分 {2} 秒' -f [int][Math]::Floor($min / 60), ($min % 60), ($sec % 60))
}
# 始めてから今までの秒数
function Get-ElapsedSeconds { return ((Get-Date) - $script:StartTime).TotalSeconds }

function ConvertTo-MatchText {
    param([string]$s)
    if ([string]::IsNullOrEmpty($s)) { return '' }
    return ($s.Normalize([Text.NormalizationForm]::FormKC) -replace '\s+', '')
}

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

function Get-FileSha256 {
    param([string]$Path)
    return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
}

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
        $lang = New-Object Windows.Globalization.Language 'ja'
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
        # 行ごとに改行で区切って返す（会社名の読み取りに行の区切りが要るため）。取れなければ従来どおり全体の文字列
        try {
            $lines = @()
            foreach ($ln in $res.Lines) { $lines += (Convert-OcrLine $ln) }
            if ($lines.Count -gt 0) { return ($lines -join "`n") }
        } catch { }
        return [string]$res.Text
    } finally { $bmp.Dispose() }
}

function Get-OcrText {
    param([string]$Path, [string]$Kind)
    $sf = Wait-WinRt ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
    if ($Kind -ne 'PDF') {
        $stream = Wait-WinRt ($sf.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        try { return (Read-OcrStream $stream) } finally { $stream.Dispose() }
    }
    $pdf = Wait-WinRt ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($sf)) ([Windows.Data.Pdf.PdfDocument])
    $pages = [Math]::Min([int]$pdf.PageCount, [Math]::Max(1, [int]$Flow.MaxPdfPages))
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
    }
    return $text
}

# 請求書の日付：「請求日」などの見出しの後の日付 → 見出しのない日付は受信日に近いものだけ
$DatePatterns = @(
    '(?<![\d\-/.])(?<y>20\d{2})年(?<m>\d{1,2})月(?<d>\d{1,2})日?',
    '令和(?<r>\d{1,2}|元)年(?<m>\d{1,2})月(?<d>\d{1,2})日?',
    '(?<![\d\-/.])(?<y>20\d{2})[/.\-](?<m>\d{1,2})[/.\-](?<d>\d{1,2})(?!\d)',
    '(?<![A-Za-z\d])R(?<r>\d{1,2})[/.\-](?<m>\d{1,2})[/.\-](?<d>\d{1,2})(?!\d)'
)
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

function Test-InlineAttachment {
    param($Att, [string]$HtmlBody)
    $cid = [string](Get-MapiProp $Att $PR_ATTACH_CONTENT_ID)
    if ($cid -and $HtmlBody -and $HtmlBody.IndexOf("cid:$cid", [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
    if (Get-MapiProp $Att $PR_ATTACHMENT_HIDDEN) { return $true }
    return $false
}

function Get-AllFolders {
    param($Folder, [bool]$IncludeSubfolders)
    $list = @($Folder)
    if ($IncludeSubfolders) { foreach ($sub in $Folder.Folders) { $list += Get-AllFolders $sub $true } }
    return $list
}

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
# この処理用の部品
# ---------------------------------------------------------------------------
function Resolve-LocalPath {
    param([string]$Path)
    if ([IO.Path]::IsPathRooted($Path)) { return $Path }
    return [IO.Path]::GetFullPath((Join-Path $ScriptDir $Path))
}

# Outlook のフォルダを道順（例：受信トレイ\99.テスト）でたどる。$Create が真なら、ないフォルダは作る。なければ $null
function Get-OutlookFolderByPath {
    param($Namespace, [string]$Mailbox, [string]$FolderPath, [bool]$Create)
    if ([string]::IsNullOrWhiteSpace($Mailbox)) { $current = $Namespace.GetDefaultFolder(6).Parent }
    else { $current = $Namespace.Folders.Item($Mailbox) }
    foreach ($part in ($FolderPath -split '[\\/]')) {
        if (-not $part) { continue }
        $next = $null
        try { $next = $current.Folders.Item($part) } catch { }
        if (-not $next) {
            if (-not $Create) { return $null }
            $next = $current.Folders.Add($part)
        }
        $current = $next
    }
    return $current
}

function Get-MessageId {
    param($Mail)
    $id = [string](Get-MapiProp $Mail $PR_INTERNET_MESSAGE_ID)
    if ($id) { return $id.Trim() }
    return ('{0}|{1}|{2}' -f $Mail.Subject, ([datetime]$Mail.ReceivedTime).ToString('yyyyMMddHHmmss'), $Mail.SenderEmailAddress)
}

function Get-CategoryList {
    param([string]$Categories)
    return @(([string]$Categories) -split '\s*[,;、]\s*' | Where-Object { $_ })
}

# 分類項目を付ける（すでに付いていれば何もしない）
function Add-MailCategory {
    param($Item, [string]$Name)
    $list = @(Get-CategoryList ([string]$Item.Categories))
    if ($list -contains $Name) { return }
    $list += $Name
    $Item.Categories = ($list -join ', ')
    $Item.Save()
}

# 同じ中身のファイルが、そのフォルダにすでにあるか
function Find-SameFileInFolder {
    param([string]$Folder, [string]$SourceFile)
    if (-not (Test-Path -LiteralPath $Folder -PathType Container)) { return '' }
    $size = (Get-Item -LiteralPath $SourceFile).Length
    $hash = Get-FileSha256 $SourceFile
    foreach ($f in @(Get-ChildItem -LiteralPath $Folder -File -ErrorAction SilentlyContinue)) {
        if ($f.Length -ne $size) { continue }
        try { if ((Get-FileSha256 $f.FullName) -eq $hash) { return $f.FullName } } catch { }
    }
    return ''
}

# 同じ名前があれば「_2」「_3」… を付ける
function Get-FreeFilePath {
    param([string]$Folder, [string]$FileName)
    $safe = Get-SafeFileName $FileName
    $base = [IO.Path]::GetFileNameWithoutExtension($safe)
    $ext  = [IO.Path]::GetExtension($safe)
    $path = Join-Path $Folder $safe
    $n = 2
    while (Test-Path -LiteralPath $path) {
        $path = Join-Path $Folder ($base + '_' + $n + $ext)
        $n++
    }
    return $path
}

# ZIP がパスワード付き（暗号化）かどうか。ZIP の目次を読み、暗号化の印が付いたファイルがあれば真
function Test-ZipEncrypted {
    param([string]$Path)
    $b = [IO.File]::ReadAllBytes($Path)
    $eocd = -1
    for ($i = $b.Length - 22; $i -ge [Math]::Max(0, $b.Length - 66000); $i--) {
        if ($b[$i] -eq 0x50 -and $b[$i + 1] -eq 0x4B -and $b[$i + 2] -eq 5 -and $b[$i + 3] -eq 6) { $eocd = $i; break }
    }
    if ($eocd -lt 0) { throw 'ZIPの形式を読めません' }
    $count = [int][BitConverter]::ToUInt16($b, $eocd + 10)
    $pos   = [int][BitConverter]::ToUInt32($b, $eocd + 16)
    for ($k = 0; $k -lt $count; $k++) {
        if ($pos + 46 -gt $b.Length) { break }
        if (-not ($b[$pos] -eq 0x50 -and $b[$pos + 1] -eq 0x4B -and $b[$pos + 2] -eq 1 -and $b[$pos + 3] -eq 2)) { break }
        $flags = [int][BitConverter]::ToUInt16($b, $pos + 8)
        if (($flags -band 1) -eq 1) { return $true }
        $pos += 46 + [int][BitConverter]::ToUInt16($b, $pos + 28) + [int][BitConverter]::ToUInt16($b, $pos + 30) + [int][BitConverter]::ToUInt16($b, $pos + 32)
    }
    return $false
}

# ZIP の中の PDF・画像だけを一時フォルダへ取り出す（ほかの種類は取り出さない。開いたり実行したりはしない）
function Expand-ZipAttachment {
    param([string]$ZipPath, [string]$ZipName)
    $res = [pscustomobject]@{ Files = @(); Encrypted = $false; Error = '' }
    try {
        $res.Encrypted = Test-ZipEncrypted $ZipPath
        if ($res.Encrypted) { return $res }
        Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
        $zip = [IO.Compression.ZipFile]::Open($ZipPath, [IO.Compression.ZipArchiveMode]::Read, [Text.Encoding]::GetEncoding(932))
        try {
            $limit = [long]([double]$Flow.MaxFileMB * 1MB)
            $n = 0
            foreach ($e in $zip.Entries) {
                if ($n -ge [int]$Flow.MaxZipEntries) { break }
                $inner = [IO.Path]::GetFileName([string]$e.FullName)   # フォルダの部分は使わない
                if (-not $inner) { continue }
                $ext = [IO.Path]::GetExtension($inner).ToLower()
                $kind = ''
                if ($ext -eq '.pdf') { $kind = 'PDF' }
                elseif ($ImageExts -contains $ext) { if ([long]$e.Length -ge [long]$Flow.MinImageBytes) { $kind = '画像' } }
                if (-not $kind) { continue }
                if ([long]$e.Length -gt $limit) { continue }
                $out = Join-Path $TempDir ([Guid]::NewGuid().ToString('N') + '_' + (Get-SafeFileName $inner))
                $ok = $true
                $total = [long]0
                $zin = $e.Open()
                $fs = [IO.File]::Create($out)
                try {
                    $buf = New-Object byte[] 81920
                    while (($r = $zin.Read($buf, 0, $buf.Length)) -gt 0) {
                        $total += $r
                        if ($total -gt $limit) { $ok = $false; break }   # 取り出すと大きくなりすぎるものは止める
                        $fs.Write($buf, 0, $r)
                    }
                } finally { $fs.Dispose(); $zin.Dispose() }
                if (-not $ok) { Remove-Item -LiteralPath $out -Force -ErrorAction SilentlyContinue; continue }
                $n++
                $res.Files += [pscustomobject]@{ Att = $null; Name = $inner; Kind = $kind; Temp = $out; Size = [double]$total; From = $ZipName; HasWord = $false; Date = $null; Company = ''; CompanyFrom = ''; Content = '' }
            }
        } finally { $zip.Dispose() }
    } catch { $res.Error = [string]$_.Exception.Message }
    return $res
}

# 文字認識の1行 → 文字列。単語の間が大きく空いているところだけ空白を入れる（日本語は1文字ずつ区切られるため）
function Convert-OcrLine {
    param($Line)
    try {
        $words = @($Line.Words | Sort-Object { $_.BoundingRect.X })
        $sb = New-Object System.Text.StringBuilder
        $prev = $null
        foreach ($w in $words) {
            if ($prev) {
                $gap = $w.BoundingRect.X - ($prev.BoundingRect.X + $prev.BoundingRect.Width)
                $h = [Math]::Max($prev.BoundingRect.Height, $w.BoundingRect.Height)
                if ($gap -gt ($h * 1.5)) { [void]$sb.Append(' ') }
            }
            [void]$sb.Append($w.Text)
            $prev = $w
        }
        return $sb.ToString()
    } catch {
        return (([string]$Line.Text) -replace '\s+', '')
    }
}

# --- 請求書の発行元の会社名を読み取る ---
$CorpForm = '株式会社|有限会社|合同会社|合資会社|合名会社|一般社団法人|一般財団法人|公益社団法人|公益財団法人|社会福祉法人|医療法人(?:社団|財団)?|特定非営利活動法人|NPO法人|\(株\)|\(有\)|\(合\)'
$Prefectures = '北海道|青森県|岩手県|宮城県|秋田県|山形県|福島県|茨城県|栃木県|群馬県|埼玉県|千葉県|東京都|神奈川県|新潟県|富山県|石川県|福井県|山梨県|長野県|岐阜県|静岡県|愛知県|三重県|滋賀県|京都府|大阪府|兵庫県|奈良県|和歌山県|鳥取県|島根県|岡山県|広島県|山口県|徳島県|香川県|愛媛県|高知県|福岡県|佐賀県|長崎県|熊本県|大分県|宮崎県|鹿児島県|沖縄県'
$NameStop  = '御中|様|殿|〒|TEL|Tel|tel|FAX|Fax|電話|代表|登録番号|T\d{13}|住所|担当|' + $Prefectures + '|\s|$'
$NameChars = '[^\s、。,:;()\[\]「」『』【】<>]'
$RePrefixCorp = '(?<!' + $NameChars + ')(?:' + $CorpForm + ')\s?(?!' + $NameStop + ')' + $NameChars + '{1,20}?(?=' + $NameStop + ')'
$ReSuffixCorp = $NameChars + '{1,20}?\s?(?:' + $CorpForm + ')'
$LeadingLabels = '^(?:請求元|発行元|発行者|会社名|社名|貴社名|取引先|宛先|請求先|受注者|発注者|売主|買主|商号|名称)'

# 「株式会社〇〇」→「〇〇」
function Get-CompanyCore {
    param([string]$Name)
    $c = (([string]$Name) -replace $CorpForm, '') -replace '\s', ''
    if ($c.Length -lt 2) { return '' }
    return $c
}
# 工事や建物の名前の一部として書かれた会社名（「〇〇(株)工場新築工事」の〇〇(株)。施主など）は、発行元ではない
$ProjectAfter  = '^(?:工場(?!長)|倉庫|様邸|邸|[^\s。、,.:;のをはがにでと]{0,12}?(?:(?:新築|改修|改装|増築|解体|修繕)工事|計画|プロジェクト))'
$ProjectInName = '(?:新築|改修|改装|増築|解体|修繕)工事|様邸|プロジェクト'
$ProjectLabelBefore = '(?:工事名称|工事件名|工事名|現場名称|現場名|物件名称|物件名|案件名|件名)\s?:?\s?$'
$ProjectAfterFlat = '^(?:(?:工場|倉庫)?(?:新築|改修|改装|増築|解体|修繕)工事|様邸)'
function Test-ProjectUse {
    param([string]$Line, [int]$Index, [int]$Length, [string]$Name)
    try {
        if ($Name -match $ProjectInName) { return $true }
        if ($Line.Substring($Index + $Length) -match $ProjectAfter) { return $true }
        if ($Line.Substring(0, $Index) -match $ProjectLabelBefore) { return $true }
    } catch { }
    return $false
}
# 自社の名前（宛名に書かれているので、発行元と間違えないように除く）
$OwnCores = @($Config.OwnCompanyNames | Where-Object { $_ } | ForEach-Object { Get-CompanyCore (ConvertTo-MatchText ([string]$_)) } | Where-Object { $_ })
function Test-OwnCompany {
    param([string]$Name)
    $c = Get-CompanyCore (ConvertTo-MatchText $Name)
    if (-not $c) { return $false }
    foreach ($o in $OwnCores) { if ($c.Contains($o) -or $o.Contains($c)) { return $true } }
    return $false
}
# 発行元＝「株式会社〇〇」「〇〇(株)」などのうち、宛名（御中・様）と自社を除き、住所・電話・登録番号の近くにあるもの
function Find-IssuerCompany {
    param([string]$Text)
    $script:IssuerScore = 0
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $lines = @($Text -split "`n" | ForEach-Object { ((([string]$_).Normalize([Text.NormalizationForm]::FormKC)) -replace '\s+', ' ').Trim() })
    $cands = @()
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $line = [string]$lines[$i]
        if (-not $line) { continue }
        $ms = @([regex]::Matches($line, $RePrefixCorp)) + @([regex]::Matches($line, $ReSuffixCorp))
        foreach ($m in $ms) {
            $name = (($m.Value -replace '\s', '') -replace $LeadingLabels, '')
            if (-not (Get-CompanyCore $name)) { continue }
            if (Test-OwnCompany $name) { continue }
            if ($name -match '銀行|信用金庫|信用組合|労働金庫|農業協同組合') { continue }   # 振込先の銀行は、発行元ではない
            $after = $line.Substring($m.Index + $m.Length)
            $isAddr = ($after -match '^\s?(御中|様|殿)')
            $isProj = (Test-ProjectUse $line $m.Index $m.Length $name)
            $last = [Math]::Min($lines.Count - 1, $i + 4)
            $block = ((@($lines[$i..$last]) | ForEach-Object { ([string]$_) -replace '\s', '' }) -join ' ')
            $score = 0
            if ($block -match '〒|TEL|電話|FAX|登録番号|T\d{13}|代表取締役') { $score += 3 }
            if ($isAddr) { $score -= 5 }
            if ($isProj) { $score -= 4 }
            $cands += [pscustomobject]@{ Name = $name; Line = $i; Score = $score; Addr = $isAddr; Proj = $isProj }
        }
    }
    if ($cands.Count -eq 0) { return '' }
    $pick = @($cands | Sort-Object @{ Expression = { $_.Score }; Descending = $true }, Line) | Select-Object -First 1
    if ($pick.Addr -or $pick.Proj) { return '' }
    $script:IssuerScore = [int]$pick.Score
    return [string]$pick.Name
}
# --- ファイル名から分かること：ほかの書類（見積書・注文請書など）か、何月分か ---
$OtherDocFileWords = @('見積', '注文請書', '請書', '注文書', '発注書', '契約書', '履歴書', '経歴書')
if ($null -ne $Flow.OtherDocFileWords) { $OtherDocFileWords = @($Flow.OtherDocFileWords | Where-Object { $_ } | ForEach-Object { [string]$_ }) }
# ファイル名が、ほかの書類の名前（見積書・注文請書など）で、「請求」が入っていないとき、その言葉を返す（そうでなければ空）
function Get-OtherDocWord {
    param([string]$FileName)
    $fn = ConvertTo-MatchText $FileName
    if (-not $fn) { return '' }
    foreach ($k in @($Flow.Keyword1)) {
        $kk = ConvertTo-MatchText ([string]$k)
        if ($kk -and $fn.IndexOf($kk, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return '' }
    }
    foreach ($w in $OtherDocFileWords) {
        $ww = ConvertTo-MatchText ([string]$w)
        if ($ww -and $fn.IndexOf($ww, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return [string]$w }
    }
    return ''
}
# ファイル名や件名の「10月分」「11月度」「10月末締め」「11月請求書」から月を決める（受信した月か、その前の2か月の範囲だけ）
function Find-NameMonth {
    param([string]$Name, [datetime]$Received)
    if ([string]::IsNullOrEmpty($Name)) { return $null }
    $t = ConvertTo-MatchText $Name
    foreach ($m in [regex]::Matches($t, '(?<!\d)(1[0-2]|0?[1-9])月(?:分|度|末締|締|請求|御請求|ご請求)')) {
        $mo = [int]$m.Groups[1].Value
        for ($k = 0; $k -le 2; $k++) {
            $c = $Received.Date.AddDays(1 - $Received.Day).AddMonths(0 - $k)
            if ($c.Month -eq $mo) { return $c }
        }
    }
    return $null
}

# --- 会社名を決める：請求書の文字 → メール（差出人の名前・本文・件名）で確かめる → ハンコの色を消して読み直す ---
$StampRetry = $true
if ($null -ne $Flow.RetryWithoutStamp) { $StampRetry = [bool]$Flow.RetryWithoutStamp }
$RotateRetry = $true
if ($null -ne $Flow.RetryRotated) { $RotateRetry = [bool]$Flow.RetryRotated }
$RotateMaxChars = 200
if ($Flow.RetryRotatedMaxChars) { $RotateMaxChars = [int]$Flow.RetryRotatedMaxChars }
$script:StampReady = $null
$script:StampWarned = $false
# メールの文章用：「株式会社〇〇の山田です。」のように、文の途中に出てくる会社名
$ReMailPrefix = '(?<!' + $NameChars + ')(?:' + $CorpForm + ')\s?(?!' + $NameStop + ')' + $NameChars + '{1,20}?(?=' + $NameStop + '|。|、|[】」』\)\]>]|です|でございます|と申|の[^\sの。、]{1,10}(?:です|と申|でございます))'

# 2つの名前の、読み違いの文字数
function Get-NameDistance {
    param([string]$A, [string]$B)
    $n = $A.Length; $m = $B.Length
    if ($n -eq 0) { return $m }
    if ($m -eq 0) { return $n }
    $prev = New-Object int[] ($m + 1)
    $cur  = New-Object int[] ($m + 1)
    for ($j = 0; $j -le $m; $j++) { $prev[$j] = $j }
    for ($i = 1; $i -le $n; $i++) {
        $cur[0] = $i
        for ($j = 1; $j -le $m; $j++) {
            $cost = 1
            if ($A[$i - 1] -ceq $B[$j - 1]) { $cost = 0 }
            $cur[$j] = [Math]::Min([Math]::Min($prev[$j] + 1, $cur[$j - 1] + 1), $prev[$j - 1] + $cost)
        }
        $tmpArr = $prev; $prev = $cur; $cur = $tmpArr
    }
    return $prev[$m]
}
# 2つの名前に共通する、つながった文字の長さ（いちばん長いもの）
function Get-CommonLength {
    param([string]$A, [string]$B)
    $best = 0
    for ($i = 0; $i -lt $A.Length; $i++) {
        for ($j = 0; $j -lt $B.Length; $j++) {
            $k = 0
            while (($i + $k) -lt $A.Length -and ($j + $k) -lt $B.Length -and $A[$i + $k] -ceq $B[$j + $k]) { $k++ }
            if ($k -gt $best) { $best = $k }
        }
    }
    return $best
}
# 同じメールの中の会社名どうしを比べる用：だいたい同じ名前か（ハンコで欠けた・読み違えた名前を、同じ会社とみなす）
function Test-LooseName {
    param([string]$A, [string]$B)
    if (-not $A -or -not $B) { return $false }
    if ($A -eq $B) { return $true }
    $min = [Math]::Min($A.Length, $B.Length)
    $max = [Math]::Max($A.Length, $B.Length)
    if ($min -ge 2 -and ($A.Contains($B) -or $B.Contains($A))) { return $true }
    $d = Get-NameDistance $A $B
    if (($max -ge 3 -and $d -le 1) -or ($max -ge 6 -and $d -le 2) -or ($max -ge 9 -and $d -le 3)) { return $true }
    $c = Get-CommonLength $A $B
    if ($c -ge 3 -and ($c * 2) -ge $min) { return $true }
    return $false
}

# メールの文章（差出人の名前・本文・件名）から会社名の候補を取り出す。宛名（御中・様）と自社は除く
function Find-MailCompanies {
    param([string]$Text, [string]$From)
    $found = @()
    if ([string]::IsNullOrEmpty($Text)) { return $found }
    $lines = @($Text -split "`n" | ForEach-Object { ((([string]$_).Normalize([Text.NormalizationForm]::FormKC)) -replace '\s+', ' ').Trim() })
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $line = [string]$lines[$i]
        if (-not $line) { continue }
        if ($line.StartsWith('>')) { continue }
        $ms = @([regex]::Matches($line, $ReMailPrefix)) + @([regex]::Matches($line, $ReSuffixCorp))
        foreach ($m in $ms) {
            $name = (($m.Value -replace '\s', '') -replace $LeadingLabels, '')
            # 「株式会社〇〇の山田です」→「株式会社〇〇」
            $name = $name -replace '(?:の[^の]{1,10})?(?:です|でございます|と申します|と申し上げます)$', ''
            $name = $name -replace '^.*(?:おります|います|ります|ました|ます|です)', ''
            if ($name -notmatch $CorpForm) { continue }
            $core = Get-CompanyCore $name
            if (-not $core) { continue }
            if (Test-OwnCompany $name) { continue }
            $after = $line.Substring($m.Index + $m.Length)
            if ($after -match '^\s?(御中|様|殿)') { continue }
            if (Test-ProjectUse $line $m.Index $m.Length $name) { continue }   # 件名の「〇〇(株)工場新築工事」などは、工事の名前
            $last = [Math]::Min($lines.Count - 1, $i + 5)
            $block = ((@($lines[$i..$last]) | ForEach-Object { ([string]$_) -replace '\s', '' }) -join ' ')
            $score = 0
            if ($block -match '〒|TEL|電話|FAX|携帯|登録番号|T\d{13}|代表取締役|@|https?:') { $score = 3 }
            $found += [pscustomobject]@{ Name = $name; Core = $core; From = $From; Score = $score; Line = $i }
        }
    }
    return $found
}
# 差出人の表示名を、ファイル名に使える形にする（会社名がどこにも見つからないときの最後の手。個人の方の請求書など）
function Get-SenderLabel {
    param([string]$SenderName)
    if ([string]::IsNullOrEmpty($SenderName)) { return '' }
    $n = (($SenderName.Normalize([Text.NormalizationForm]::FormKC)) -replace '<[^>]*>', '').Trim()
    $n = $n.Trim('"', "'", ' ')
    if (-not $n -or $n -match '@') { return '' }
    if ($n -match '^(?:info|mail|keiri|seikyu|noreply|no-reply|admin|support|office|sales|contact|経理|総務|事務|請求|営業|受付|代表)') { return '' }
    $n = ($n -replace '\s+', ' ').Trim()
    if ($n.Length -lt 2 -or $n.Length -gt 25) { return '' }
    if (Test-OwnCompany $n) { return '' }
    if ($n -match '^[\x20-\x7E]+$') { $n = $n -replace ' ', '_' }
    return $n
}
# このメールにある会社名の候補（頼りになる順）：差出人の名前 → 本文の署名（住所・電話の近く）→ 件名 → 本文のほかの場所
#   最後に、差出人の表示名そのもの（Weak。会社名かどうかは分からないので、ほかに何も見つからないときだけ使う）
function Get-MailCompanyNames {
    param([string]$SenderName, [string]$Body, [string]$Subject)
    $all = @()
    try { $all += @(Find-MailCompanies $SenderName '差出人の名前') } catch { }
    $bc = @()
    try {
        $b = [string]$Body
        if ($b.Length -gt 8000) { $b = $b.Substring(0, 8000) }
        $bc = @(Find-MailCompanies $b '本文')
    } catch { }
    $all += @($bc | Where-Object { $_.Score -ge 3 })
    try { $all += @(Find-MailCompanies $Subject '件名') } catch { }
    $all += @($bc | Where-Object { $_.Score -lt 3 })
    $out = @(); $seen = @{}
    foreach ($c in $all) {
        if ($seen.ContainsKey($c.Core)) { continue }
        $seen[$c.Core] = $true
        $out += $c
    }
    # 転送されたメール（FW:）は、差出人が発行元ではないので、表示名は使わない
    if ($out.Count -eq 0 -and ([string]$Subject) -notmatch '^\s*(?:FW|FWD|転送)\s*[:：]') {
        $label = ''
        try { $label = Get-SenderLabel $SenderName } catch { $label = '' }
        if ($label) { $out += [pscustomobject]@{ Name = $label; Core = $label; From = '差出人の名前（会社名かどうかは不明）'; Score = 0; Line = 0; Weak = $true } }
    }
    return $out
}
# メールにある会社名のうち、請求書の文字と合うもの：①請求書の中にそのまま出てくる ②読み取った会社名とだいたい同じ
function Select-MailCompany {
    param([string]$OcrName, [string]$Text, $MailNames)
    $names = @($MailNames | Where-Object { $_ -and -not $_.Weak })
    if ($names.Count -eq 0) { return $null }
    $t = ConvertTo-MatchText $Text
    if ($t) { foreach ($c in $names) { if ($c.Core.Length -ge 3 -and $t.IndexOf([string]$c.Core, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $c } } }
    if ($OcrName) {
        $oc = Get-CompanyCore (ConvertTo-MatchText $OcrName)
        if ($oc) { foreach ($c in $names) { if (Test-LooseName $oc ([string]$c.Core)) { return $c } } }
    }
    return $null
}

# 赤い色を消すための準備（赤いハンコは白に近くなり、黒い文字は黒のまま残る）
function Initialize-StampFilter {
    if ($null -ne $script:StampReady) { return $script:StampReady }
    $script:StampReady = $false
    try {
        Add-Type -AssemblyName System.Drawing
        $cm = New-Object System.Drawing.Imaging.ColorMatrix
        # 赤の明るさだけで白黒にし、明るいところ（赤いハンコ・紙の地色）は白、暗いところ（黒い文字）は黒に寄せる
        $cm.Matrix00 = 2.8; $cm.Matrix01 = 2.8; $cm.Matrix02 = 2.8
        $cm.Matrix10 = 0;  $cm.Matrix11 = 0;  $cm.Matrix12 = 0
        $cm.Matrix20 = 0;  $cm.Matrix21 = 0;  $cm.Matrix22 = 0
        $cm.Matrix33 = 1;  $cm.Matrix44 = 1
        $cm.Matrix40 = -0.7; $cm.Matrix41 = -0.7; $cm.Matrix42 = -0.7
        $script:StampMatrix = $cm
        $script:StampReady = $true
    } catch { }
    return $script:StampReady
}
# 1ページ目を、画像を直してから読み直す。使えないときは空
#   Mode：stamp ＝ ハンコ（赤い色）を消す／rot90・rot180・rot270 ＝ 向きを変える（横向き・逆さまのスキャン用）
function Get-StampFreeText {
    param([string]$Path, [string]$Kind, [string]$Mode = 'stamp')
    if ($Mode -eq 'stamp' -and -not $StampRetry) { return '' }
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return '' }
    if (-not (Initialize-Ocr)) { return '' }
    if (-not (Initialize-StampFilter)) { return '' }
    $cf = ''
    if ($CacheDir) {
        try {
            $cf = Join-Path $CacheDir ((Get-FileSha256 $Path) + '.' + $Mode + '.txt')
            if (Test-Path -LiteralPath $cf) { return [string][IO.File]::ReadAllText($cf, [Text.Encoding]::UTF8) }
        } catch { $cf = '' }
    }
    $text = ''
    $failed = $false
    $src = $null; $dst = $null; $g = $null; $attr = $null; $ms = $null; $ras = $null; $page = $null
    if (-not (Test-Path -LiteralPath $TempDir)) { New-Item -ItemType Directory -Path $TempDir -Force | Out-Null }
    $tmpPng = Join-Path $TempDir ([Guid]::NewGuid().ToString('N') + '_stamp.png')
    try {
        $ms = New-Object System.IO.MemoryStream
        if ($Kind -eq 'PDF') {
            $sf = Wait-WinRt ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
            $pdf = Wait-WinRt ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($sf)) ([Windows.Data.Pdf.PdfDocument])
            $page = $pdf.GetPage([uint32]0)
            $ras = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
            $opt = New-Object Windows.Data.Pdf.PdfPageRenderOptions
            $w = [Math]::Min([double]$script:OcrMaxDim, [double]$page.Size.Width * 2.5)
            $h = [double]$page.Size.Height * ($w / [double]$page.Size.Width)
            if ($h -gt $script:OcrMaxDim) { $w = $w * ($script:OcrMaxDim / $h) }
            $opt.DestinationWidth = [uint32][Math]::Floor($w)
            Wait-WinRtAction ($page.RenderToStreamAsync($ras, $opt))
            $ras.Seek(0)
            $net = [System.IO.WindowsRuntimeStreamExtensions]::AsStream($ras)
            $net.CopyTo($ms)
        } else {
            $bytes = [IO.File]::ReadAllBytes($Path)
            $ms.Write($bytes, 0, $bytes.Length)
        }
        $ms.Position = 0
        $src = New-Object System.Drawing.Bitmap($ms)
        # 写真の向き（横向きで撮った写真など）を直す
        try {
            if ($src.PropertyIdList -contains 274) {
                $o = [int]$src.GetPropertyItem(274).Value[0]
                if ($o -eq 3) { $src.RotateFlip([System.Drawing.RotateFlipType]::Rotate180FlipNone) }
                elseif ($o -eq 6) { $src.RotateFlip([System.Drawing.RotateFlipType]::Rotate90FlipNone) }
                elseif ($o -eq 8) { $src.RotateFlip([System.Drawing.RotateFlipType]::Rotate270FlipNone) }
            }
        } catch { }
        if ($Mode -eq 'rot90') { $src.RotateFlip([System.Drawing.RotateFlipType]::Rotate90FlipNone) }
        elseif ($Mode -eq 'rot180') { $src.RotateFlip([System.Drawing.RotateFlipType]::Rotate180FlipNone) }
        elseif ($Mode -eq 'rot270') { $src.RotateFlip([System.Drawing.RotateFlipType]::Rotate270FlipNone) }
        $dst = New-Object System.Drawing.Bitmap($src.Width, $src.Height, [System.Drawing.Imaging.PixelFormat]::Format24bppRgb)
        $g = [System.Drawing.Graphics]::FromImage($dst)
        $g.Clear([System.Drawing.Color]::White)
        $attr = New-Object System.Drawing.Imaging.ImageAttributes
        if ($Mode -eq 'stamp') { $attr.SetColorMatrix($script:StampMatrix) }
        $rect = New-Object System.Drawing.Rectangle(0, 0, $src.Width, $src.Height)
        $g.DrawImage($src, $rect, 0, 0, $src.Width, $src.Height, [System.Drawing.GraphicsUnit]::Pixel, $attr)
        $g.Dispose(); $g = $null
        $dst.Save($tmpPng, [System.Drawing.Imaging.ImageFormat]::Png)
        $text = [string](Get-OcrText $tmpPng '画像')
    } catch {
        $failed = $true
        $text = ''
        if (-not $script:StampWarned) {
            $script:StampWarned = $true
            Write-Host ("※ 画像を直して読み直すこと（ハンコの色を消す・向きを変える）ができない添付がありました（そのまま続けます）: " + $_.Exception.Message) -ForegroundColor Yellow
        }
    } finally {
        if ($g) { try { $g.Dispose() } catch { } }
        if ($attr) { try { $attr.Dispose() } catch { } }
        if ($dst) { try { $dst.Dispose() } catch { } }
        if ($src) { try { $src.Dispose() } catch { } }
        if ($ms) { try { $ms.Dispose() } catch { } }
        if ($ras) { try { $ras.Dispose() } catch { } }
        if ($page) { try { $page.Dispose() } catch { } }
        Remove-Item -LiteralPath $tmpPng -Force -ErrorAction SilentlyContinue
    }
    if ($cf -and -not $failed) { try { [IO.File]::WriteAllText($cf, $text, (New-Object System.Text.UTF8Encoding($false))) } catch { } }
    return $text
}

# 文字をほとんど読み取れない添付は、横向き・逆さまにスキャンされていることがあるので、向きを変えて読み直す
#   はっきり多く読めた向きがあれば、その文字を返す（なければ空）
function Get-RotatedText {
    param([string]$Path, [string]$Kind, [int]$BaseLength)
    if (-not $RotateRetry) { return '' }
    $best = ''; $bestLen = 0
    foreach ($mode in @('rot90', 'rot270', 'rot180')) {
        $t = ''
        try { $t = [string](Get-StampFreeText $Path $Kind $mode) } catch { $t = '' }
        $len = (ConvertTo-MatchText $t).Length
        if ($len -gt $bestLen) { $best = $t; $bestLen = $len }
    }
    if ($bestLen -ge ($BaseLength * 2) -and $bestLen -ge ($BaseLength + 100)) { return $best }
    return ''
}

# 業者一覧があれば、一覧の表記にそろえる（一覧を使わない版では、読み取ったまま）
function Resolve-ListName {
    param([string]$OcrName, [string]$Text, [string]$SenderAdr)
    $script:VendorHow = ''
    if (Get-Command Resolve-VendorName -CommandType Function -ErrorAction SilentlyContinue) { return [string](Resolve-VendorName $OcrName $Text $SenderAdr) }
    if ($OcrName) { $script:VendorHow = 'ocr' }
    return $OcrName
}

# 添付1つの会社名を決める。決め手は $script:CompanyFrom に入る
#   1) 請求書の文字に、業者一覧の会社名がある／読み取った会社名が一覧の会社名とほぼ同じ → 一覧の表記
#   2) メール（差出人の名前・本文・件名）にある会社名が、請求書の文字と合う → メールの表記（文字認識の読み違いがない）
#   3) ハンコの色を消して読み直し、1) 2) をもう一度
#   4) 読み取った会社名（住所・電話などの近くにあるもの）
#   5) 差出人が業者一覧にある → 一覧の表記
#   6) メールにある会社名（差出人の名前 → 本文の署名 → 件名）
function Resolve-Company {
    param([string]$Text, [string]$SenderAdr, $MailNames, [string]$Path, [string]$Kind, [bool]$TryStamp)
    $script:CompanyFrom = ''
    $script:CompanyWeak = $false   # 請求書の文字だけで決めた（業者一覧にもメールにも裏付けがない）会社名か
    $script:CompanyAlt = ''        # そのとき、代わりに使える会社名（差出人のアドレス → メールにある会社名 → 差出人の名前）
    $script:CompanyAltFrom = ''
    $names = @($MailNames | Where-Object { $_ })
    $ocr = ''
    $ocrScore = 0
    if ($Text) { try { $ocr = [string](Find-IssuerCompany $Text); $ocrScore = [int]$script:IssuerScore } catch { $ocr = '' } }
    $listName = Resolve-ListName $ocr $Text $SenderAdr
    $how = [string]$script:VendorHow
    if ($how -eq 'text' -or $how -eq 'similar') { $script:CompanyFrom = '請求書'; return $listName }
    $mc = Select-MailCompany $ocr $Text $names
    if ($mc) { $script:CompanyFrom = '請求書とメール'; return (Resolve-ListName ([string]$mc.Name) '' '') }
    if ($TryStamp -and $Text) {
        $t2 = ''
        try { $t2 = [string](Get-StampFreeText $Path $Kind) } catch { $t2 = '' }
        if ($t2) {
            $ocr2 = ''
            $score2 = 0
            try { $ocr2 = [string](Find-IssuerCompany $t2); $score2 = [int]$script:IssuerScore } catch { $ocr2 = '' }
            $list2 = Resolve-ListName $ocr2 $t2 $SenderAdr
            $how2 = [string]$script:VendorHow
            if ($how2 -eq 'text' -or $how2 -eq 'similar') { $script:CompanyFrom = 'ハンコの色を消して読み直し'; return $list2 }
            $mc = Select-MailCompany $ocr2 $t2 $names
            if ($mc) { $script:CompanyFrom = 'ハンコの色を消して読み直し'; return (Resolve-ListName ([string]$mc.Name) '' '') }
            if ($ocr2) {
                $c1 = ''
                if ($ocr) { $c1 = Get-CompanyCore (ConvertTo-MatchText $ocr) }
                $c2 = Get-CompanyCore (ConvertTo-MatchText $ocr2)
                # 読み直した名前を使うのは、最初に読めなかったときと、最初の名前と似ているが違うとき（まったく別の名前なら、最初のほうを残す）
                if (-not $ocr) { $ocr = $ocr2; $ocrScore = $score2; $script:CompanyFrom = 'ハンコの色を消して読み直し' }
                elseif ($c1 -ne $c2 -and (Test-LooseName $c1 $c2)) { $ocr = $ocr2; $ocrScore = $score2; $script:CompanyFrom = 'ハンコの色を消して読み直し' }
            }
        }
    }
    # 差出人のアドレスが業者一覧にあるか
    $senderName = ''
    if ($how -eq 'sender' -and $listName) { $senderName = [string]$listName }
    elseif ($SenderAdr) { try { $sn = [string](Resolve-ListName '' '' $SenderAdr); if ($sn -and $script:VendorHow -eq 'sender') { $senderName = $sn } } catch { $senderName = '' } }
    # 読み取った会社名の近くに住所・電話などがなく、差出人が業者一覧にある（別の会社）ときは、業者一覧のほうを使う
    if ($ocr -and $ocrScore -le 0 -and $senderName) { $script:CompanyFrom = '差出人のアドレス（業者一覧）'; return $senderName }
    $strongMail = @($names | Where-Object { -not $_.Weak -and ($_.From -ne '本文' -or $_.Score -ge 3) }) | Select-Object -First 1
    # 読み取った会社名の近くに住所・電話などがなく、メールにはっきりした会社名があるときは、メールのほうを使う
    if ($ocr -and $ocrScore -le 0 -and $strongMail) { $script:CompanyFrom = 'メールの' + [string]$strongMail.From; return (Resolve-ListName ([string]$strongMail.Name) '' '') }
    if ($ocr) {
        if (-not $script:CompanyFrom) { $script:CompanyFrom = '請求書' }
        $script:CompanyWeak = $true
        if ($senderName) { $script:CompanyAlt = $senderName; $script:CompanyAltFrom = '差出人のアドレス（業者一覧）' }
        elseif ($names.Count -gt 0) { $script:CompanyAlt = [string](Resolve-ListName ([string]$names[0].Name) '' ''); $script:CompanyAltFrom = 'メールの' + [string]$names[0].From }
        return $ocr
    }
    if ($how -eq 'sender' -and $listName) { $script:CompanyFrom = '差出人のアドレス（業者一覧）'; return $listName }
    if ($names.Count -gt 0) { $script:CompanyFrom = 'メールの' + [string]$names[0].From; return (Resolve-ListName ([string]$names[0].Name) '' '') }
    return ''
}

# --- 格納するときのファイル名：「会社の名前　内容」（会社名は「株式会社」などを除く） ---
#   内容＝請求書に書かれた工事名・現場名などを短くしたもの（〇〇様邸、〇〇民泊、店の名前 など）
$NameSep = [string][char]0x3000
$UnknownContent = '請求書'
$ContentMaxLen = 20
$ContentLabels = @('工事名称', '工事件名', '工事名', '現場名称', '現場名', '物件名称', '物件名', '案件名', '件名')
$KnownContents = @()
if ($null -ne $Config.FileName) {
    if ($null -ne $Config.FileName.Separator) { $NameSep = [string]$Config.FileName.Separator }
    if ($null -ne $Config.FileName.UnknownContent) { $UnknownContent = [string]$Config.FileName.UnknownContent }
    if ($Config.FileName.MaxContentLength) { $ContentMaxLen = [int]$Config.FileName.MaxContentLength }
    if ($null -ne $Config.FileName.ContentLabels) { $ContentLabels = @($Config.FileName.ContentLabels | Where-Object { $_ } | ForEach-Object { [string]$_ }) }
    if ($null -ne $Config.FileName.KnownContents) { $KnownContents = @($Config.FileName.KnownContents | Where-Object { $_ } | ForEach-Object { [string]$_ }) }
}
$ContentLabelRe = ''
if ($ContentLabels.Count -gt 0) {
    $ContentLabelRe = '(?:' + ((@($ContentLabels | Sort-Object -Property Length -Descending | ForEach-Object { [regex]::Escape((ConvertTo-MatchText $_)) })) -join '|') + ')'
}
$ContentNameChars = '[^\s:、。,()\[\]「」『』【】<>/\\|]'
$ContentWorkWords = '新築|改修|改装|改築|増築|増改築|解体|内装|外装|外構|リフォーム|リノベーション|修繕|補修|設備|電気|塗装|防水|建築|土木|造成|舗装|給排水|空調|追加|雑|その他|工事|作業|一式|代金|費用|御請求書|ご請求書|請求書|御請求|ご請求|請求|の件|について'
$BigCities = '札幌|仙台|さいたま|千葉|横浜|川崎|相模原|新潟|静岡|浜松|名古屋|京都|大阪|堺|神戸|岡山|広島|北九州|福岡|熊本'
# 頭に付く「(仮称)」「令和8年度」「10月分」「請求書」や、住所（○○県○○市、○○市○○区）は、内容の名前から除く
$ContentLead  = '^(?:\(仮称?\)|仮称|(?:令和|平成|R)\d{1,2}年度?|20\d\d年度?|\d{1,2}月(?:分|度|末締め?|末〆|締め?|〆)?|御請求書|ご請求書|請求書|御請求|ご請求|(?:' + $Prefectures + ')(?:[^市区町村]{1,5}[市町村])?|(?:' + $BigCities + ')市[^市区]{1,4}区|[:\-_・~「『【\[])'
$ContentTrail = '(?:' + $ContentWorkWords + '|\d{1,2}月(?:分|度)?|(?:令和|平成|R)?\d{1,4}年度?|第?\d+[回期次]|分|[:\-_・~」』】\]]|\([^()]{0,10}\))$'

# 内容として使わない言葉：用紙の見出し（見出しの隣の見出しを拾ったもの）、それだけでは何のことか分からない言葉
$ContentNotName = '(?:金額|番号|会社名|社名|期限|期日|場所|住所|電話|振込先|口座|合計|小計|消費税|税込|税抜|備考|摘要|数量|単価|品名|内訳|明細|担当者?|発行日|請求日|日付|支払|納期|工期|氏名|名称|TEL|FAX)$|^(?:工場|倉庫|事務所|店舗|住宅|本社|支店|現場|建物|先行|差額|追加|訂正|再送|出来高|常用|契約分?|契約外|雑|その他|一式|工事|作業)+$'
# 内容として使えるか（数字や日付だけ、会社名、宛名、「請求書」だけ、は使わない）
function Test-ContentOk {
    param([string]$Value)
    if ([string]::IsNullOrEmpty($Value)) { return $false }
    if ($Value.Length -lt 2) { return $false }
    if ($Value -match '^[\d\W年月日円分度第回号]+$') { return $false }
    if ($Value -match $CorpForm) { return $false }
    if ($Value -match '(?:御中|殿)$') { return $false }
    foreach ($o in $OwnCores) { if ($o -and $Value.IndexOf([string]$o, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $false } }   # 自社の名前は、内容ではない
    if ($Value -match '^(?:御|ご)?請求') { return $false }
    if ($Value -match '^[\d\W円OoＯ〇lI]+$') { return $false }   # 金額の読み違い（「330′OOO円」など）
    if ($Value -match $ContentNotName) { return $false }           # 用紙の見出し（「金額」「登録番号」など）や、それだけでは分からない言葉
    if ($Value -match '^[ンーっゃゅょッャュョァィゥェォ]') { return $false }
    return $true
}

# 「工事名:(仮称)山田様邸新築工事」→「山田様邸」、「〇〇民泊改修工事」→「〇〇民泊」、決めてある名前（店の名前など）があればその名前
function Get-ShortContent {
    param([string]$Value)
    if ([string]::IsNullOrEmpty($Value)) { return '' }
    $s = ConvertTo-MatchText $Value
    for ($n = 0; $n -lt 8; $n++) {
        $t = $s
        if ($ContentLabelRe) { $t = $t -replace ('^(?:御|ご)?' + $ContentLabelRe + ':?'), '' }
        $t = $t -replace $ContentLead, ''
        if ($t -eq $s) { break }
        $s = $t
    }
    # 「〇〇株式会社工場新築工事」→「〇〇工場新築工事」（内容の名前には「株式会社」などを入れない）
    $s = $s -replace $CorpForm, ''
    if ($s.Length -lt 2) { return '' }
    foreach ($k in $KnownContents) {
        $kk = ConvertTo-MatchText ([string]$k)
        if ($kk -and $s.IndexOf($kk, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return [string]$k }
    }
    # 「〇〇様邸」「〇〇民泊」：頭に付いた番号・記号・「の」などは除く（「18山田様邸」→「山田様邸」、「の海辺民泊」→「海辺民泊」）
    foreach ($p in @('様邸', '民泊')) {
        $m = [regex]::Match($s, '^.{1,15}?' + $p)
        if (-not $m.Success) { continue }
        $v = (([string]$m.Value) -replace '^[\d\W_]+', '') -replace '^の(?=[\p{IsCJKUnifiedIdeographs}\p{IsKatakana}])', ''
        if ($v.Length -le $p.Length) { return '' }
        return $v
    }
    $m = [regex]::Match($s, '^(.{1,15}?邸)(?:' + $ContentWorkWords + '|$)')
    if ($m.Success) { return $m.Groups[1].Value }
    # 「〇〇ビル改修工事に伴う電気設備工事」→「〇〇ビル改修工事」まで
    $t = $s -replace '(?:に伴う|における|に係る|に関する|に付帯する).*$', ''
    # 「〇〇改修工事先行解体工事…」→「〇〇改修工事」まで（最初の工事の名前より後ろは除く）
    $t = $t -replace '^(.{2,}?(?:新築|改修|改装|改築|増築|増改築|解体|修繕|補修)工事).+$', '$1'
    if ($t.Length -lt 2) { $t = $s }
    for ($n = 0; $n -lt 12; $n++) {
        $u = $t -replace $ContentTrail, ''
        if ($u -eq $t) { break }
        $t = $u
    }
    if ($t.Length -ge 2) { $s = $t }
    if ($s.Length -gt $ContentMaxLen) { $s = $s.Substring(0, $ContentMaxLen) }
    return $s
}

# 文章の中から「〇〇様邸」「〇〇民泊」、決めてある名前を探す（ファイル名・件名・本文にも使う）
function Find-ContentPattern {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $t = ($Text.Normalize([Text.NormalizationForm]::FormKC)) -replace '_', ' '   # ファイル名の「_」は区切り
    $flat = $t -replace '\s+', ''
    foreach ($k in $KnownContents) {
        $kk = ConvertTo-MatchText ([string]$k)
        if ($kk -and $flat.IndexOf($kk, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return [string]$k }
    }
    foreach ($p in @('様邸', '民泊')) {
        foreach ($m in [regex]::Matches($t, $ContentNameChars + '{1,15}?' + $p)) {
            # 文の途中から拾ったとき（「…お世話になっております山田様邸」など）は、文の切れ目より後だけを使う
            $v = ([string]$m.Value) -replace '^.*(?:ます|です|ました|でした|おります|ません|下さい|ください|および|及び|ならびに|並びに|として|につき|ですが|なお|また)', ''
            if ($v.Length -le $p.Length) { continue }
            $c = Get-ShortContent $v
            if (Test-ContentOk $c) { return $c }
        }
    }
    return ''
}

# 請求書の文字から内容を読み取る：①「工事名」「現場名」「件名」などの見出しの後 → ②「〇〇様邸」「〇〇民泊」など
function Find-ContentName {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $lines = @($Text -split "`n" | ForEach-Object { ((([string]$_).Normalize([Text.NormalizationForm]::FormKC)) -replace '\s+', ' ').Trim() })
    if ($ContentLabelRe) {
        $re = '(?:^|\s)(?:御|ご)?' + $ContentLabelRe + '\s?:?\s?(?<v>.*)$'
        for ($i = 0; $i -lt $lines.Count; $i++) {
            $m = [regex]::Match([string]$lines[$i], $re)
            if (-not $m.Success) { continue }
            $v = ([string]$m.Groups['v'].Value).Trim()
            if (-not $v -and ($i + 1) -lt $lines.Count) { $v = [string]$lines[$i + 1] }
            if (-not $v) { continue }
            if ($v -match '御中') { continue }   # 宛名の行は、内容ではない
            # 値は、最初の区切り（大きな空白）まで。それで決まらなければ、次のかたまりも足す
            $tok = @($v -split ' ' | Where-Object { $_ })
            if ($tok.Count -eq 0) { continue }
            $c = Get-ShortContent ([string]$tok[0])
            if (Test-ContentOk $c) { return $c }
            if ($tok.Count -ge 2) {
                $c = Get-ShortContent (([string]$tok[0]) + ([string]$tok[1]))
                if (Test-ContentOk $c) { return $c }
            }
        }
    }
    return (Find-ContentPattern $Text)
}

# --- 内容の名前を選ぶ（文字認識の読み違いを、ファイル名に入れないための確かめ） ---
# めったに使わない漢字（JIS 第1水準にない漢字）が入っているか。文字認識の読み違いは、こうした漢字になりやすい
$script:SjisEnc = $null
function Test-RareChar {
    param([string]$Value)
    if ([string]::IsNullOrEmpty($Value)) { return $false }
    if ($null -eq $script:SjisEnc) { try { $script:SjisEnc = [Text.Encoding]::GetEncoding(932) } catch { $script:SjisEnc = $false } }
    if (-not $script:SjisEnc) { return $false }
    foreach ($ch in $Value.ToCharArray()) {
        $code = [int]$ch
        if ($code -lt 0x3400) { continue }
        if ($code -gt 0x9FFF -and ($code -lt 0xF900 -or $code -gt 0xFAFF)) { continue }
        $b = $script:SjisEnc.GetBytes([string]$ch)
        if ($b.Length -ne 2) { return $true }
        $v = ([int]$b[0]) * 256 + [int]$b[1]
        if ($v -lt 0x889F -or $v -gt 0x9872) { return $true }
    }
    return $false
}

# 文字認識で読み取った内容を、そのまま使ってよいか
#   メール（件名・本文・ファイル名）にも同じ言葉がある → 使う
#   「〇〇様邸」「〇〇民泊」、決めてある名前 → 使う
#   3文字以下、または、めったに使わない漢字が入っている → 読み違いのおそれがあるので使わない
function Test-ContentTrust {
    param([string]$Value, [string]$MailText)
    if ([string]::IsNullOrEmpty($Value)) { return $false }
    $flat = ConvertTo-MatchText $MailText
    if ($flat -and $flat.IndexOf((ConvertTo-MatchText $Value), [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
    if ($Value -match '(?:様邸|民泊|邸)$') { return $true }
    foreach ($k in $KnownContents) { if ([string]$k -eq $Value) { return $true } }
    if ($Value.Length -le 3) { return $false }
    if (Test-RareChar $Value) { return $false }
    return $true
}

# ファイル名・件名から、内容の名前らしい部分を探す（人が入力した文字なので、読み違いがない）
#   「〇〇工事」、「〇〇 請求書」の〇〇、件名の『〇〇』「〇〇」、件名の「〇〇の件」「〇〇について」
$GenChars = '[^\s_【】「」『』<>/\\|:、。,←→]'
$GenStart = '(?:(?<=^|[\s_\-【】「」『』<>/\\|:、。,←→])|(?<=御中|様))'
$GenSkipWords = '請求|送付|送信|見積|注文|支払|入金|振込|確認|連絡|依頼|お願い|訂正|再送|変更|延長|契約|期間|案内|お知らせ|添付|資料|書類'
function Find-GenericContent {
    param([string]$Text, [bool]$IsFile)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $t = $Text.Normalize([Text.NormalizationForm]::FormKC)
    if ($IsFile) { $t = $t -replace '\.[A-Za-z0-9]{1,5}$', '' }
    else { $t = $t -replace '^(?:\s*(?:RE|FW|FWD)\s*:\s*)+', '' }
    $t = $t -replace $CorpForm, ''
    $t = $t -replace '^\s*\(?(?:訂正|再送|再|修正)\)\s*', ''   # 頭の「訂正）」「（再送）」は除く
    $cands = New-Object System.Collections.Generic.List[string]
    if (-not $IsFile) {
        foreach ($m in [regex]::Matches($t, '[『「]([^』」]{2,30})[』」]')) { $cands.Add([string]$m.Groups[1].Value) }
    }
    $patterns = @(
        ($GenStart + '(?<v>' + $GenChars + '{2,30}?(?:' + $ContentWorkWords + ')*工事)'),
        ($GenStart + '(?<v>' + $GenChars + '{2,30}?)\s*(?:御|ご)?請求書')
    )
    if (-not $IsFile) { $patterns += ($GenStart + '(?<v>[^\s【】「」『』<>/\\|:、。,←→]{2,30}?)(?:の件|について)') }
    foreach ($p in $patterns) {
        $re = New-Object regex($p, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        $pos = 0
        while ($pos -lt $t.Length) {
            $m = $re.Match($t, $pos)
            if (-not $m.Success) { break }
            $cands.Add([string]$m.Groups['v'].Value)
            $pos = $m.Index + 1
        }
    }
    foreach ($raw in $cands) {
        if (-not $raw) { continue }
        if (($raw.Split('(').Count) -ne ($raw.Split(')').Count)) { continue }   # かっこが片方だけ → 途中から拾っている
        if ($raw -notmatch '工事$' -and $raw -match $GenSkipWords) { continue }
        $c = Get-ShortContent $raw
        if (-not (Test-ContentOk $c)) { continue }
        if ($c -match ('^(?:' + $ContentWorkWords + '|・)+$')) { continue }   # 「外構工事」など、工事の種類だけの言葉は使わない
        if ($c -match $GenSkipWords) { continue }
        return $c
    }
    return ''
}

# 添付1つの内容の名前を決める
#   1) 元のファイル名にある「〇〇様邸」「〇〇民泊」、決めてある名前
#   2) 添付から読み取った内容（メールにある名前とほぼ同じなら、メールの表記にそろえる。読み違いらしいものは使わない）
#   3) 件名・本文にある「〇〇様邸」「〇〇民泊」、決めてある名前
#   4) 元のファイル名 → 件名 にある、内容の名前らしい部分
function Select-Content {
    param([string]$OcrContent, [string]$FileName, [string]$Subject, [string]$Body, [string]$MailContent)
    $c = ''
    try { $c = Find-ContentPattern $FileName } catch { $c = '' }
    if ($c) { return $c }
    $o = [string]$OcrContent
    if ($o) {
        if ($MailContent -and $o -ne $MailContent) {
            if ($o.Contains($MailContent)) { return $MailContent }
            if ($o.Length -ge 4 -and [Math]::Abs($o.Length - $MailContent.Length) -le 1 -and (Get-NameDistance $o $MailContent) -le 1) { return $MailContent }
        }
        if (Test-ContentTrust $o ($FileName + ' ' + $Subject + ' ' + $Body)) { return $o }
    }
    if ($MailContent) { return $MailContent }
    try { $c = Find-GenericContent $FileName $true } catch { $c = '' }
    if ($c) { return $c }
    try { $c = Find-GenericContent $Subject $false } catch { $c = '' }
    return $c
}

# 会社名から「株式会社」などを除く
function Get-CompanyShort {
    param([string]$Company)
    if ([string]::IsNullOrEmpty($Company)) { return '' }
    $c = Get-CompanyCore (ConvertTo-MatchText $Company)
    if (-not $c) { $c = ([string]$Company).Trim() }
    return $c
}

# 格納するときのファイル名：「会社の名前　内容.拡張子」
#   内容が読み取れないときは「会社の名前　請求書」。会社名も内容も読み取れないときは、元のファイル名のまま
function Get-SaveName {
    param([string]$FileName, [string]$Company, [string]$Content, $Month = $null)
    $comp = Get-CompanyShort $Company
    $cont = [string]$Content
    if (-not $comp -and -not $cont) { return $FileName }
    if (-not $cont) { $cont = $UnknownContent }
    $parts = @()
    if ($comp) { $parts += $comp }
    # 内容が会社名と同じとき（件名に会社名が書いてあっただけ、など）は、内容は読み取れなかったものとして扱う
    if ($cont -and $comp -and ($cont -eq $comp -or $comp.Contains($cont) -or $cont.Contains($comp))) { $cont = $UnknownContent }
    if ($cont -and $cont -ne $comp) { $parts += $cont }
    if ($Month -and $FileNameMonth) {
        $md = [datetime]$Month
        $parts += $FileNameMonth.Replace('{M}', [string]$md.Month).Replace('{MM}', $md.ToString('MM')).Replace('{yyyy}', $md.ToString('yyyy'))
    }
    return (Get-SafeFileName (($parts -join $NameSep) + [IO.Path]::GetExtension((Get-SafeFileName $FileName))))
}

function ConvertTo-HtmlText { param($s) return [System.Net.WebUtility]::HtmlEncode([string]$s) }

# 一覧を HTML と CSV に書き出す
function Write-Report {
    param($Rows, [string]$HtmlPath, [string]$CsvPath, [string]$Title, [string]$Note)
    $cols = @('判定', '理由', '受信日時', '差出人', '件名', '請求日', 'コピー先', '格納先', '添付ファイル', '格納するファイル名', '結果')
    $Rows | Select-Object $cols | Export-Csv -LiteralPath $CsvPath -NoTypeInformation -Encoding UTF8
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append(@'
<!doctype html>
<html lang="ja"><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'">
<title>請求メール処理</title>
<style>
body{margin:0;padding:16px;background:#f5f6f8;color:#1d2330;font:14px/1.6 "Yu Gothic UI","Meiryo",sans-serif}
h1{font-size:20px;margin:0 0 4px}.note{color:#5d6473;margin:0 0 12px}
table{border-collapse:collapse;width:100%;background:#fff}
th,td{border:1px solid #dde1e7;padding:6px 8px;text-align:left;vertical-align:top;word-break:break-all}
th{background:#eef1f5;white-space:nowrap}
tr.do td:first-child{background:#e3f2e5;font-weight:700}
tr.skip td:first-child{background:#fff4d6}
tr.manual td:first-child{background:#ffd9b3;font-weight:700}
tr.out td{color:#7a808c}
.ok{color:#2e7d32;font-weight:700}.ng{color:#c62828;font-weight:700}
</style></head><body>
'@)
    [void]$sb.Append("<h1>$(ConvertTo-HtmlText $Title)</h1><p class=""note"">$(ConvertTo-HtmlText $Note)</p><table><tr>")
    foreach ($c in $cols) { [void]$sb.Append("<th>$(ConvertTo-HtmlText $c)</th>") }
    [void]$sb.Append('</tr>')
    foreach ($r in $Rows) {
        $cls = 'out'
        if ($r.判定 -eq '処理する') { $cls = 'do' } elseif ($r.判定 -eq '手作業で確認') { $cls = 'manual' } elseif ($r.判定 -eq 'スキップ') { $cls = 'skip' }
        [void]$sb.Append("<tr class=""$cls"">")
        foreach ($c in $cols) {
            $v = [string]$r.$c
            $td = ConvertTo-HtmlText $v
            if ($c -eq '結果' -and $v) {
                if ($v -like '完了*') { $td = "<span class=""ok"">$td</span>" } elseif ($v -like 'エラー*') { $td = "<span class=""ng"">$td</span>" }
            }
            [void]$sb.Append("<td>$td</td>")
        }
        [void]$sb.Append('</tr>')
    }
    [void]$sb.Append('</table></body></html>')
    [System.IO.File]::WriteAllText($HtmlPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
}

function New-Row {
    return [pscustomobject][ordered]@{
        判定 = ''; 理由 = ''; 受信日時 = ''; 差出人 = ''; 件名 = ''; 請求日 = ''; コピー先 = ''; 格納先 = ''; 添付ファイル = ''; 格納するファイル名 = ''; 結果 = ''
        EntryID = ''; StoreID = ''; MessageId = ''; CopyFolderName = ''; DestDir = ''; Files = @(); CopyExists = $false
    }
}

# ---------------------------------------------------------------------------
# 1. Outlook に接続
# ---------------------------------------------------------------------------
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
$mailbox = [string]$Olk.Mailbox
# コピー先のある場所。CopyMailbox が空なら、調べるメールボックスと同じ。
# テスト用の Outlook データファイル（このPCだけにあるもの）の名前を入れると、そこへコピーする
$copyMailbox = [string]$Olk.CopyMailbox
if (-not $copyMailbox) { $copyMailbox = $mailbox }
if ([string]$Olk.CopyMailbox) {
    # 名前の空白の全角・半角の違いは気にせず、Outlook の左側に出ている名前から探す
    $storeOk = $false
    $want = ConvertTo-MatchText $copyMailbox
    try {
        foreach ($top in $ns.Folders) {
            if ((ConvertTo-MatchText ([string]$top.Name)) -eq $want) { $copyMailbox = [string]$top.Name; $storeOk = $true; break }
        }
    } catch { }
    if (-not $storeOk) {
        Write-Host "コピー先の「$copyMailbox」が Outlook に見つかりません。" -ForegroundColor Red
        Write-Host 'Outlook の左側に、その名前のデータファイルが表示されているか確認してください。何も変更せずに終了します。' -ForegroundColor Red
        exit 1
    }
}
# しるしの分類項目を、コピー元（受信トレイ側の本物のメール）にも付けるか。false ならコピー先にだけ付ける
$markOriginal = $true
if ($null -ne $Olk.MarkOriginal) { $markOriginal = [bool]$Olk.MarkOriginal }
$copyLabel = [string]$Olk.CopyRoot
if ([string]$Olk.CopyMailbox) { $copyLabel = $copyMailbox + '\' + [string]$Olk.CopyRoot }

$months = [int]$Olk.MonthsBack
if ($months -le 0) { $months = 1 }
$since  = (Get-Date).Date.AddMonths(0 - $months)
$filter = "[ReceivedTime] >= '" + $since.ToString('g') + "'"

$markCategory = [string]$Olk.MarkCategory
$storageRoot  = Resolve-LocalPath ([string]$Sto.Root)
# 格納先の確認。絶対パスで指定されたフォルダは勝手に作らない（空白の全角・半角の違いだけなら、実際にあるフォルダを使う）
if (-not (Test-Path -LiteralPath $storageRoot -PathType Container)) {
    if ([IO.Path]::IsPathRooted([string]$Sto.Root)) {
        $found = ''
        $parentDir = Split-Path -Parent $storageRoot
        if ($parentDir -and (Test-Path -LiteralPath $parentDir -PathType Container)) {
            $want = ConvertTo-MatchText (Split-Path -Leaf $storageRoot)
            $hit = Get-ChildItem -LiteralPath $parentDir -Directory -ErrorAction SilentlyContinue | Where-Object { (ConvertTo-MatchText $_.Name) -eq $want } | Select-Object -First 1
            if ($hit) { $found = $hit.FullName }
        }
        if (-not $found) {
            Write-Host "格納先のフォルダが見つかりません: $storageRoot" -ForegroundColor Red
            Write-Host 'ドライブがつながっているか、フォルダの名前が合っているかを確認してください。何も変更せずに終了します。' -ForegroundColor Red
            exit 1
        }
        $storageRoot = $found
    } else {
        New-Item -ItemType Directory -Path $storageRoot -Force | Out-Null
    }
}
$rows  = New-Object System.Collections.Generic.List[object]
$count = 0
$fatal = ''
$ocrOk = $true

try {
    # --- 調べない場所（コピー先や、人がコピーした控えのフォルダ） ---
    $excludePaths = @()
    foreach ($p in @($Olk.ExcludeRoots)) {
        if (-not $p) { continue }
        $ef = Get-OutlookFolderByPath $ns $mailbox ([string]$p) $false
        if ($ef) { $excludePaths += [string]$ef.FolderPath }
    }
    $ef = Get-OutlookFolderByPath $ns $copyMailbox ([string]$Olk.CopyRoot) $false
    if ($ef) { $excludePaths += [string]$ef.FolderPath }

    # --- コピー先にすでにあるメール（二重にコピーしないため） ---
    $copied = @{}
    $copyRoot = Get-OutlookFolderByPath $ns $copyMailbox ([string]$Olk.CopyRoot) $false
    if ($copyRoot) {
        $cf = "[ReceivedTime] >= '" + $since.AddDays(-1).ToString('g') + "'"
        foreach ($folder in (Get-AllFolders $copyRoot $true)) {
            foreach ($ci in $folder.Items.Restrict($cf)) {
                try { if ($ci.Class -eq 43) { $copied[(Get-MessageId $ci)] = [string]$folder.Name } }
                finally { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ci) } catch { } }
            }
        }
    }

    # --- 調べるメール ---
    $sources = @()
    $sfName = [string]$Olk.SearchFolderName
    if ($sfName) {
        $sf = Find-SearchFolder $ns $mailbox $sfName
        if ($sf) { $sources += [pscustomobject]@{ Label = "「$sfName」"; Folder = $sf } }
        else { Write-Host "※ 検索フォルダー「$sfName」が見つからないため、受信トレイなど設定のフォルダを調べます。" -ForegroundColor Yellow }
    }
    if ($sources.Count -eq 0) {
        foreach ($fp in @($Olk.Folders)) {
            $fd = Get-OutlookFolderByPath $ns $mailbox ([string]$fp) $false
            if ($fd) { $sources += [pscustomobject]@{ Label = [string]$fd.FolderPath; Folder = $fd } }
        }
    }
    if ($sources.Count -eq 0) { throw '調べるフォルダが見つかりません（config.json の Outlook の設定を確認してください）。' }

    foreach ($src in $sources) {
        Write-Host ('メールを確認中: ' + $src.Label + '（' + $since.ToString('yyyy/MM/dd') + ' 以降）')
        try { $items = $src.Folder.Items.Restrict($filter) } catch { $items = $src.Folder.Items }
        $newFirst = $false
        try { $items.Sort('[ReceivedTime]', $true); $newFirst = $true } catch { }

        foreach ($mail in $items) {
            $attObjs = @()
            try {
                if ($mail.Class -ne 43) { continue }
                $received = [datetime]$mail.ReceivedTime
                if ($received -lt $since) { if ($newFirst) { break } else { continue } }
                $mailFolder = ''; $mailStore = ''
                try {
                    $parent = $mail.Parent
                    $mailFolder = [string]$parent.FolderPath
                    $mailStore  = [string]$parent.StoreID
                    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($parent)
                } catch { }
                $inExcluded = $false
                foreach ($ep in $excludePaths) { if ($mailFolder -and $mailFolder.StartsWith($ep)) { $inExcluded = $true } }
                if ($inExcluded) { continue }
                $count++
                if (($count % 25) -eq 0) { Write-Progress -Activity 'メールを確認中' -Status "$count 件目" }

                $subject = [string]$mail.Subject
                $body    = [string]$mail.Body

                # ① 件名か本文に「請求」がある？
                if (-not (Test-ContainsAny "$subject`n$body" $Flow.Keyword1)) { continue }

                $row = New-Row
                $row.受信日時 = $received.ToString('yyyy/MM/dd HH:mm')
                $row.差出人   = [string]$mail.SenderName
                $row.件名     = $subject
                $row.EntryID  = [string]$mail.EntryID
                $row.StoreID  = $mailStore

                # ② PDF か画像の添付がある？（本文に埋め込まれた画像や小さい画像は数えない）
                $htmlBody = ''
                try { $htmlBody = [string]$mail.HTMLBody } catch { }
                $zipNotes = @()   # 中を確認できなかった ZIP（パスワード付きなど）
                foreach ($att in $mail.Attachments) {
                    if ($att.Type -ne 1) { continue }
                    $name = [string]$att.FileName
                    $ext  = [IO.Path]::GetExtension($name).ToLower()
                    if ($ext -eq '.pdf') { $kind = 'PDF' }
                    elseif ($ImageExts -contains $ext) {
                        if ([double]$att.Size -lt [double]$Flow.MinImageBytes) { continue }
                        if (Test-InlineAttachment $att $htmlBody) { continue }
                        $kind = '画像'
                    }
                    elseif ($ext -eq '.zip') {
                        # ZIP は中の PDF・画像を取り出して、ふつうの添付と同じように扱う
                        if ([double]$att.Size -gt [double]$Flow.MaxZipMB * 1MB) { $zipNotes += "$name（大きすぎるため未確認）"; continue }
                        $ztmp = Join-Path $TempDir ([Guid]::NewGuid().ToString('N') + '.zip')
                        $att.SaveAsFile($ztmp)
                        $zr = Expand-ZipAttachment $ztmp $name
                        if ($zr.Encrypted) { $zipNotes += "$name（パスワード付き）" }
                        elseif ($zr.Error) { $zipNotes += "$name（開けませんでした）" }
                        else { $attObjs += @($zr.Files) }
                        continue
                    }
                    else { continue }
                    $attObjs += [pscustomobject]@{ Att = $att; Name = $name; Kind = $kind; Temp = ''; Size = [double]$att.Size; From = ''; HasWord = $false; Date = $null; Company = ''; CompanyFrom = ''; Content = '' }
                }
                $row.添付ファイル = (@(@($attObjs | ForEach-Object { if ($_.From) { "$($_.Name)（$($_.From) の中）" } else { $_.Name } }) + $zipNotes) -join ' / ')
                if ($attObjs.Count -eq 0 -and $zipNotes.Count -eq 0) {
                    $row.判定 = '対象外'; $row.理由 = '② PDF・画像の添付がない（ZIPの中も含む）'
                    $rows.Add($row); continue
                }

                # スキップするもの（しるし済み・対象外の分類・スキップする言葉）
                $cats = @(Get-CategoryList ([string]$mail.Categories))
                if ($markCategory -and ($cats -contains $markCategory)) {
                    $row.判定 = 'スキップ'; $row.理由 = "処理済み（分類「$markCategory」あり）"
                    $rows.Add($row); continue
                }
                $row.MessageId = Get-MessageId $mail
                if (-not $markOriginal -and $copied.ContainsKey($row.MessageId)) {
                    $row.判定 = 'スキップ'; $row.理由 = "処理済み（コピー先の「$($copied[$row.MessageId])」にあり）"
                    $rows.Add($row); continue
                }
                $skipCat = @($cats | Where-Object { @($Olk.SkipCategories) -contains $_ }) | Select-Object -First 1
                if ($skipCat) {
                    $row.判定 = 'スキップ'; $row.理由 = "分類「$skipCat」あり"
                    $rows.Add($row); continue
                }
                $skipWord = ''
                foreach ($w in @($Flow.SkipKeywords)) {
                    if ($w -and ("$subject`n$body`n$($row.添付ファイル)").IndexOf([string]$w, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $skipWord = [string]$w; break }
                }
                if ($skipWord) {
                    $row.判定 = 'スキップ'; $row.理由 = "「$skipWord」のメールのため"
                    $rows.Add($row); continue
                }

                # 中を確認できない ZIP（パスワード付きなど）があるメールは、自動では処理しない
                if ($zipNotes.Count -gt 0) {
                    $row.判定 = '手作業で確認'; $row.理由 = 'ZIPの中を確認できません：' + ($zipNotes -join '、')
                    $rows.Add($row); continue
                }

                # ③ 本文か、添付の中に「請求書」がある？（添付は文字認識で読む。日付もここで読む）
                $bodyHas = Test-ContainsAny $body $Flow.Keyword2
                $key2 = @($Flow.Keyword2 | ForEach-Object { ConvertTo-MatchText ([string]$_) } | Where-Object { $_ })
                $read = 0
                $mailNames = $null
                foreach ($a in $attObjs) {
                    $text = ''
                    if (-not $a.Temp) {   # ZIP から取り出したものは、すでに一時フォルダにある
                        $a.Temp = Join-Path $TempDir ([Guid]::NewGuid().ToString('N') + '_' + (Get-SafeFileName $a.Name))
                        $a.Att.SaveAsFile($a.Temp)
                    }
                    $tmp = $a.Temp
                    if ($read -ge [int]$Flow.MaxAttachmentsToRead) { continue }
                    if ([double]$a.Size -gt [double]$Flow.MaxFileMB * 1MB) { continue }
                    if (-not (Initialize-Ocr)) { $ocrOk = $false; continue }
                    $read++
                    try {
                        $text = Get-OcrText $tmp $a.Kind
                        $a.HasWord = Test-ContainsAny (ConvertTo-MatchText $text) $key2
                        # ファイル名が「見積書」「注文請書」などで「請求」が入っていないものは、請求書として扱わない
                        if ($a.HasWord -and (Get-OtherDocWord ([string]$a.Name))) { $a.HasWord = $false }
                        $a.Date = Find-InvoiceDate $text $received
                        $a.Content = Find-ContentName $text
                    } catch { }
                    # 会社名：請求書の文字 → メール（差出人の名前・本文・件名）で確かめる → 請求書の添付は、ハンコの色を消して読み直す
                    if ($null -eq $mailNames) { try { $mailNames = @(Get-MailCompanyNames ([string]$mail.SenderName) $body $subject) } catch { $mailNames = @() } }
                    try { $a.Company = Resolve-Company ([string]$text) '' $mailNames ([string]$tmp) ([string]$a.Kind) ([bool]$a.HasWord); $a.CompanyFrom = [string]$script:CompanyFrom } catch { }
                }
                $attHas = @($attObjs | Where-Object { $_.HasWord }).Count -gt 0
                if (-not $bodyHas -and -not $attHas) {
                    $row.判定 = '対象外'
                    if ($ocrOk) { $row.理由 = '③ 本文にも添付の中にも「請求書」がない' } else { $row.理由 = '③ 本文に「請求書」がない（添付は文字認識が使えず未確認）' }
                    $rows.Add($row); continue
                }

                # 月 ＝ 請求書に書かれた日付の月（「請求書」があった添付の日付を優先）。読み取れなければ受信した月
                $dated = @($attObjs | Where-Object { $_.HasWord -and $_.Date }) | Select-Object -First 1
                if (-not $dated) { $dated = @($attObjs | Where-Object { $_.Date }) | Select-Object -First 1 }
                if ($dated) { $invDate = [datetime]$dated.Date; $row.請求日 = $invDate.ToString('yyyy/MM/dd') }
                else {
                    # 添付から日付を読み取れないときは、ファイル名 → 件名 の「10月分」「11月請求書」などの月。それもなければ受信した月
                    $nm = $null; $nmSrc = ''
                    foreach ($sa in @($attObjs | Where-Object { $_.HasWord })) {
                        if (-not $nm) { try { $nm = Find-NameMonth ([string]$sa.Name) $received } catch { $nm = $null }; if ($nm) { $nmSrc = 'ファイル名の月' } }
                    }
                    if (-not $nm) { try { $nm = Find-NameMonth $subject $received } catch { $nm = $null }; if ($nm) { $nmSrc = '件名の月' } }
                    if ($nm) { $invDate = [datetime]$nm; $row.請求日 = $invDate.ToString('yyyy/MM') + '（' + $nmSrc + 'から）' }
                    else { $invDate = $received; $row.請求日 = '読み取れず（受信した月で処理）' }
                }

                $row.CopyFolderName = ([string]$Olk.CopyFolderName).Replace('{M}', [string]$invDate.Month).Replace('{MM}', $invDate.ToString('MM')).Replace('{yyyy}', $invDate.ToString('yyyy'))
                $yearName  = ([string]$Sto.YearFolder).Replace('{yyyy}', $invDate.ToString('yyyy'))
                $monthName = ([string]$Sto.MonthFolder).Replace('{M}', [string]$invDate.Month).Replace('{MM}', $invDate.ToString('MM'))
                $row.DestDir = Join-Path (Join-Path $storageRoot $yearName) $monthName
                $row.CopyExists = $copied.ContainsKey($row.MessageId)
                # 格納するファイル名：ファイル名に会社名がなければ、請求書から読み取った会社名を付ける
                #   会社名は、その添付から読み取ったもの。読み取れなければ、同じメールの請求書から読み取ったもの
                $mailCompany = ''
                $mc = @($attObjs | Where-Object { $_.HasWord -and $_.Company }) | Select-Object -First 1
                if (-not $mc) { $mc = @($attObjs | Where-Object { $_.Company }) | Select-Object -First 1 }
                if ($mc) { $mailCompany = [string]$mc.Company }
                # ファイル名に入れる内容（〇〇様邸 など）が添付から読み取れないときのために、件名・本文からも探しておく
                $mailContent = ''
                try { $mailContent = Find-ContentPattern $subject } catch { }
                        $bodyHead = [string]$body
                if ($bodyHead.Length -gt 3000) { $bodyHead = $bodyHead.Substring(0, 3000) }
                if (-not $mailContent) { try { $mailContent = Find-ContentPattern $bodyHead } catch { } }
                # 格納するのは、中に「請求書」とある添付（請求書のPDF・画像）だけ。ほかの添付は格納しない
                #   月は、その添付から読み取った月。読み取れなければ、このメールの月（格納先と同じ）
                $invoiceAtts = @($attObjs | Where-Object { $_.HasWord })
                $row.Files = @($invoiceAtts | ForEach-Object {
                    $comp = [string]$_.Company
                    $cfrom = [string]$_.CompanyFrom
                    if (-not $comp) { $comp = $mailCompany; $cfrom = '' }
                    $fm = $invDate
                    if ($_.Date) { $fm = [datetime]$_.Date }
                    # 内容：元のファイル名の「〇〇様邸」など → その添付から読み取ったもの（読み違いらしいものは使わない）→ 件名・本文 → ファイル名・件名の工事名らしい部分
                    $ocrCont = [string]$_.Content
                    $orgName = [string]$_.Name
                    $orgTemp = $_.Temp
                    $cont = ''
                    try { $cont = [string](Select-Content $ocrCont $orgName ([string]$subject) $bodyHead $mailContent) } catch { $cont = $ocrCont }
                    [pscustomobject]@{ Name = (Get-SaveName $orgName $comp $cont $fm); Temp = $orgTemp; NoContent = (-not $cont); CompanyFrom = $cfrom }
                })
                $notStored = $attObjs.Count - $invoiceAtts.Count
                if ($row.Files.Count -gt 0) {
                    $row.格納するファイル名 = (@($row.Files | ForEach-Object { $_.Name }) -join ' / ')
                    if (-not $mailCompany) { $row.格納するファイル名 += '（会社名は読み取れず）' }
                    $fromNotes = @($row.Files | ForEach-Object { [string]$_.CompanyFrom } | Where-Object { $_ -and $_ -ne '請求書' -and $_ -ne '請求書とメール' } | Select-Object -Unique)
                    if ($fromNotes.Count -gt 0) { $row.格納するファイル名 += '（会社名の決め手：' + ($fromNotes -join '・') + '）' }
                    if (@($row.Files | Where-Object { $_.NoContent }).Count -gt 0) {
                        if ($mailCompany) { $row.格納するファイル名 += "（内容は読み取れず、「$($UnknownContent)」としています）" } else { $row.格納するファイル名 += '（内容も読み取れず、元のファイル名のまま）' }
                    }
                    if ($FileNameMonth -and -not $dated) { $row.格納するファイル名 += '（月は添付から読み取れず、受信した月）' }
                    if ($notStored -gt 0) { $row.格納するファイル名 += "（請求書と確認できない添付 $notStored 件は格納しません）" }
                } else {
                    $row.格納するファイル名 = '格納なし（中に「請求書」と確認できた添付がありません。メールのコピーだけ行います）'
                }

                $row.コピー先 = $copyLabel + '\' + $row.CopyFolderName
                if ($row.CopyExists) { $row.コピー先 += '（コピー済み）' }
                if ($row.Files.Count -gt 0) { $row.格納先 = $row.DestDir } else { $row.格納先 = '（格納なし）' }
                $row.判定 = '処理する'
                $why = @()
                if ($bodyHas) { $why += '本文に「請求書」' }
                if ($attHas) { $why += '添付の中に「請求書」' }
                $row.理由 = ($why -join '・')
                $rows.Add($row)
            }
            catch {
                if (Test-OutlookDisconnected $_) { throw }
                $er = New-Row
                try { $er.受信日時 = ([datetime]$mail.ReceivedTime).ToString('yyyy/MM/dd HH:mm'); $er.差出人 = [string]$mail.SenderName; $er.件名 = [string]$mail.Subject } catch { }
                $er.判定 = '対象外'; $er.理由 = "確認中にエラー：$($_.Exception.Message)"
                $rows.Add($er)
            }
            finally {
                foreach ($a in @($attObjs)) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($a.Att) } catch { } }
                try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) } catch { }
                if (($count % 50) -eq 0) { [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
            }
        }
    }
}
catch {
    if (Test-OutlookDisconnected $_) { $fatal = 'Outlook との接続が途中で切れました（Outlook が閉じた可能性があります）。' }
    else { $fatal = "途中で止まりました: $($_.Exception.Message)" }
}
Write-Progress -Activity 'メールを確認中' -Completed

# ---------------------------------------------------------------------------
# 2. 予定の一覧を表示
# ---------------------------------------------------------------------------
$logDir = Resolve-LocalPath ([string]$Config.Log.Folder)
if (-not (Test-Path -LiteralPath $logDir)) { New-Item -ItemType Directory -Path $logDir -Force | Out-Null }
$stamp    = (Get-Date).ToString('yyyyMMdd_HHmmss')
$htmlPath = Join-Path $logDir ("請求メール処理_$stamp.html")
$csvPath  = Join-Path $logDir ("請求メール処理_$stamp.csv")

$order  = @{ '処理する' = 0; '手作業で確認' = 1; 'スキップ' = 2; '対象外' = 3 }
$sorted = @($rows | Sort-Object @{ Expression = { $order[[string]$_.判定] } }, @{ Expression = { $_.受信日時 }; Descending = $true })
$todo   = @($sorted | Where-Object { $_.判定 -eq '処理する' })

$scanSec = Get-ElapsedSeconds
$note = "かかった時間 $(Format-Elapsed $scanSec)。調べたメール $count 件のうち、「請求」を含むもの $($sorted.Count) 件。処理する $($todo.Count) 件。まだ何も変更していません。"
if ($fatal) { $note = "$fatal ここまでの分を表示しています。" + $note }
Write-Report $sorted $htmlPath $csvPath '請求メール処理：予定の一覧（まだ実行していません）' $note

Write-Host ''
Write-Host '================ 予定 ================'
Write-Host "調べたメール            : $count 件"
Write-Host "「請求」を含むメール    : $($sorted.Count) 件"
Write-Host "  処理する              : $($todo.Count) 件" -ForegroundColor Green
$manualCount = @($sorted | Where-Object { $_.判定 -eq '手作業で確認' }).Count
if ($manualCount -gt 0) { Write-Host "  手作業で確認          : $manualCount 件（パスワード付きZIPなど。自動では処理しません）" -ForegroundColor Yellow }
Write-Host "  スキップ              : $(@($sorted | Where-Object { $_.判定 -eq 'スキップ' }).Count) 件"
Write-Host "  対象外                : $(@($sorted | Where-Object { $_.判定 -eq '対象外' }).Count) 件"
if (-not $ocrOk) { Write-Host ("※ 文字認識が使えないため、添付の中の「請求書」と日付は確認できていません: " + $script:OcrNote) -ForegroundColor Yellow }
if ($fatal) { Write-Host "※ $fatal" -ForegroundColor Red }
Write-Host ''
Write-Host "コピー先（Outlook）     : $copyLabel\○月分"
Write-Host "格納先（フォルダ）      : $storageRoot\<年>\<月>"
if ($markOriginal) { Write-Host "付ける分類項目          : $markCategory（コピー元とコピー先）" } else { Write-Host "付ける分類項目          : $markCategory（コピー先だけ）" }
Write-Host "予定の一覧              : $htmlPath"
Write-Host ("かかった時間            : " + (Format-Elapsed $scanSec) + "（メールを調べ終わるまで）")
try { Start-Process -FilePath $htmlPath } catch { }

$done = $false
if ($todo.Count -eq 0) {
    Write-Host ''
    Write-Host '処理するメールはありません。'
}
elseif ($fatal) {
    Write-Host ''
    Write-Host '途中で止まったため、実行はしません。Outlook を開いたまま、もう一度やり直してください。' -ForegroundColor Red
}
else {
    Write-Host ''
    Write-Host "上の $($todo.Count) 件について、メールのコピー・添付の格納・分類項目の設定を行います。" -ForegroundColor Cyan
    $answer = Read-Host '実行する場合は yes と入力して Enter（それ以外は何もせず終了）'
    if ($answer -eq 'yes') {
        $runStart = Get-Date
        # -------------------------------------------------------------------
        # 3. 実行（コピー → 格納 → 分類項目）
        # -------------------------------------------------------------------
        $copyRoot = Get-OutlookFolderByPath $ns $copyMailbox ([string]$Olk.CopyRoot) $true
        if ($markCategory) { try { if (-not $ns.Categories.Item($markCategory)) { [void]$ns.Categories.Add($markCategory) } } catch { try { [void]$ns.Categories.Add($markCategory) } catch { } } }
        $i = 0
        foreach ($row in $todo) {
            $i++
            Write-Progress -Activity '実行中' -Status "$i / $($todo.Count)" -PercentComplete (100 * $i / $todo.Count)
            $did = @()
            try {
                if ($row.StoreID) { $mail = $ns.GetItemFromID($row.EntryID, $row.StoreID) } else { $mail = $ns.GetItemFromID($row.EntryID) }

                # メールをコピー（すでにコピーがあればしない）
                $copyItem = $null
                if (-not $row.CopyExists) {
                    $dest = $null
                    try { $dest = $copyRoot.Folders.Item($row.CopyFolderName) } catch { }
                    if (-not $dest) { $dest = $copyRoot.Folders.Add($row.CopyFolderName) }
                    $tmpCopy  = $mail.Copy()
                    $copyItem = $tmpCopy.Move($dest)
                    $did += 'コピー'
                } else { $did += 'コピー済みのため省略' }

                # 添付を格納（同じ中身のファイルがあれば入れない）
                if (@($row.Files).Count -gt 0 -and -not (Test-Path -LiteralPath $row.DestDir)) { New-Item -ItemType Directory -Path $row.DestDir -Force | Out-Null }
                $saved = 0; $same = 0
                foreach ($f in @($row.Files)) {
                    if (Find-SameFileInFolder $row.DestDir $f.Temp) { $same++; continue }
                    Copy-Item -LiteralPath $f.Temp -Destination (Get-FreeFilePath $row.DestDir $f.Name)
                    $saved++
                }
                $did += "格納 $saved 件"
                if ($same -gt 0) { $did += "同じファイルがあり省略 $same 件" }

                # しるしの分類項目（コピー元とコピー先）
                if ($markCategory) {
                    if ($markOriginal) { Add-MailCategory $mail $markCategory }
                    if ($copyItem) { Add-MailCategory $copyItem $markCategory }
                    if ($markOriginal) { $did += '分類' } elseif ($copyItem) { $did += '分類（コピー先だけ）' }
                }
                $row.結果 = '完了（' + ($did -join '、') + '）'
            }
            catch {
                $row.結果 = 'エラー：' + $_.Exception.Message + $(if ($did.Count) { '（済：' + ($did -join '、') + '）' } else { '' })
            }
        }
        Write-Progress -Activity '実行中' -Completed
        $done = $true
        $okCount = @($todo | Where-Object { $_.結果 -like '完了*' }).Count
        $ngCount = @($todo | Where-Object { $_.結果 -like 'エラー*' }).Count
        $runSec = ((Get-Date) - $runStart).TotalSeconds
        Write-Report $sorted $htmlPath $csvPath '請求メール処理：実行結果' "処理する $($todo.Count) 件のうち、完了 $okCount 件、エラー $ngCount 件。かかった時間：調べるのに $(Format-Elapsed $scanSec)、実行に $(Format-Elapsed $runSec)。"
        Write-Host ''
        Write-Host '================ 結果 ================'
        Write-Host "完了   : $okCount 件" -ForegroundColor Green
        if ($ngCount -gt 0) { Write-Host "エラー : $ngCount 件（一覧の「結果」を見てください）" -ForegroundColor Red }
        Write-Host "結果の一覧 : $htmlPath"
        Write-Host ("かかった時間 : 実行に " + (Format-Elapsed $runSec) + "（調べるのに " + (Format-Elapsed $scanSec) + "、合わせて " + (Format-Elapsed ($scanSec + $runSec)) + "）")
        try { Start-Process -FilePath $htmlPath } catch { }
    }
    else {
        Write-Host '何も変更せずに終了しました。'
    }
}

Remove-Item -LiteralPath $TempDir -Recurse -Force -ErrorAction SilentlyContinue
try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ns) } catch { }
try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) } catch { }
