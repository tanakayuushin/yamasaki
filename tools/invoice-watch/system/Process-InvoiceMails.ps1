<#
.SYNOPSIS
  請求メール処理（添付で判断する版）

.DESCRIPTION
  過去1か月のメールを、2つの入口で判定する。
    【添付の入口】PDF・画像・ZIP（中の PDF・画像）の添付があるメール → 添付の中身（文字認識）で判断
        処理する … 添付が請求書と判断できる
        要確認   … 「請求」に関係しそうだが、請求書とは言い切れない
    【リンクの入口】添付がない（または添付は請求書でない）メール
        要確認（リンク） … 件名・本文に「請求」があり、請求書を受け取るリンクらしきものがある
  「処理する」のメールだけ、予定の一覧を見せたあと yes でコピー・格納・分類を行う。
  一度文字認識した添付の結果は、このパソコンの決まった場所（%LOCALAPPDATA%\請求メール処理\ocr_cache）に記録し、次からは読み直さない。

  -Check を付けると「答え合わせ」：人が処理済みのメール（控えのフォルダ）を同じ判定に通して一覧にする（何も変更しない）。
  -Watch を付けると「未処理チェック」：人がまだ処理していない請求書のメールを、コピー先の「○月分」へコピーし、人の確認が必要なメール（リンクの請求書、コピーもれ・保存もれの候補など）を一覧にする。PDF は保存しない。この版の、ふだんの使い方。
  -StoreCheck を付けると「保存もれの確認」：請求書の添付が、人の保存先のフォルダに入っているかを調べて一覧にする（何も変更しない）。
  Windows PowerShell 5.1 と、デスクトップ版（従来の）Outlook が必要。
#>
[CmdletBinding()]
param([string]$ConfigPath = '', [switch]$Check, [switch]$Compare, [switch]$Unmark, [switch]$Reset, [switch]$Open, [switch]$LinkSetup, [switch]$StoreCheck, [switch]$Watch, [switch]$WatchReset)
# 未処理チェック（-Watch）は、照合と同じ調べ方をしてから、人がまだ処理していない請求書のメールをコピーし、人の確認が必要なメールを一覧にする（PDF は保存しない）
if ($Watch) { $Compare = [switch]$true }
# 保存もれの確認（-StoreCheck）は、照合と同じ調べ方をしてから、保存先のフォルダと突き合わせる
if ($StoreCheck) { $Compare = [switch]$true }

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
# このファイルの版（黒い画面の最初に表示する。上書きできているかの確認用）
$ToolVersion = '2026-12-25-19'
$Flow = $Config.Flow
# 添付が請求書に見えても、件名・本文に「請求」がないメールは「処理する」にせず「要確認」にする（設定になければ、そうする）
$RequireTextWord = $true
if ($null -ne $Flow.RequireKeywordInTextToProcess) { $RequireTextWord = [bool]$Flow.RequireKeywordInTextToProcess }
# 格納するファイル名に付ける月の書き方（{M} {MM} {yyyy} が使える。空にすると月を付けない。設定になければ「{M}月分」）
$FileNameMonth = ''
if ($null -ne $Config.Storage -and $null -ne $Config.Storage.FileNameMonth) { $FileNameMonth = [string]$Config.Storage.FileNameMonth }
# 請求日を読み取れないとき、受信した日がこの日までなら「前の月」の請求書として扱う（0 でこの扱いをやめる。設定になければ 10）
$FallbackPrevDay = 10
if ($null -ne $Config.InvoiceDate -and $null -ne $Config.InvoiceDate.FallbackPrevMonthUntilDay) { $FallbackPrevDay = [int]$Config.InvoiceDate.FallbackPrevMonthUntilDay }
# 請求書サービスのリンクと言えるURLの目印（設定になければ、LinkPatterns から、どのサイトにもある「download」を除いたもの）
$StrongLinkPatterns = @($Flow.StrongLinkPatterns | Where-Object { $_ })
if ($StrongLinkPatterns.Count -eq 0) { $StrongLinkPatterns = @($Flow.LinkPatterns | Where-Object { $_ -and ([string]$_) -ne 'download' }) }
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

# --- 大きな見出し（書類のいちばん上のほうにある、大きな文字の「請求書」「注文請書」など）---
#   文字認識は、文字ごとの位置と大きさも返すので、「上のほうにあって、本文よりはっきり大きい文字」を見出しとみなす
#   ※ 今は使わない（初期値 false）。実際に使ってみたところ、処理できる範囲が狭くなったため。
#      使うときだけ、config.json の "Flow" に "UseBigTitle": true を書く（前の設定の "UseTitle" は見ない）
$UseTitle = $false
if ($null -ne $Flow.UseBigTitle) { $UseTitle = [bool]$Flow.UseBigTitle }
$TitleTopRatio = 0.45      # ページの上から、この割合までにある文字だけを見る
if ($Flow.TitleTopRatio) { $TitleTopRatio = [double]$Flow.TitleTopRatio }
$TitleSizeRatio = 1.3      # 本文の文字の高さの、この倍より大きい文字だけを見る
if ($Flow.TitleSizeRatio) { $TitleSizeRatio = [double]$Flow.TitleSizeRatio }
# 大きな見出しが「請求書」の添付は、件名・本文に「請求」がないメールでも「処理する」にする
$TitleAllowsNoTextWord = $true
if ($null -ne $Flow.TitleAllowsNoTextWord) { $TitleAllowsNoTextWord = [bool]$Flow.TitleAllowsNoTextWord }
# 大きな見出しが、ほかの書類（注文書・注文請書・見積書など）の添付は、請求書として扱わず「要確認」にする
$TitleOtherToCheck = $true
if ($null -ne $Flow.TitleOtherToCheck) { $TitleOtherToCheck = [bool]$Flow.TitleOtherToCheck }
# true にすると、大きな見出しの「請求書」を読み取れた添付だけを処理する（読み取れない添付は、すべて「要確認」）
$RequireInvoiceTitle = $false
if ($null -ne $Flow.RequireInvoiceTitle) { $RequireInvoiceTitle = [bool]$Flow.RequireInvoiceTitle }
# 見出しのときだけ、ほかの書類とみなす言葉（「注文」だけ、のような短い見出しのため）
$TitleOtherExtra = @('注文', '発注')   # 「契約」「納品」などは入れない（請求書の用紙にも、大きな文字で書かれていることがあるため）
if ($Flow.TitleOtherWords) { $TitleOtherExtra = @($Flow.TitleOtherWords | Where-Object { $_ }) }
$script:LastTitle = ''
$script:PageTitles = @()
$script:TitleCount = 0

# 見出しの文字が、どの書類を表すか。Kind：invoice（請求書）／other（注文請書・見積書など）／''（書類の種類の言葉ではない）
function Get-TitleType {
    param([string]$Title)
    $res = [pscustomobject]@{ Kind = ''; Word = '' }
    $t = ConvertTo-MatchText $Title
    if (-not $t) { return $res }
    $notTitle = '^(?:番号|の番号|no|№|ナンバー|発行日|日付|の件|について)'   # 「請求書番号」「注文書No」などは、題名ではない
    foreach ($w in @($Flow.Keyword2 | ForEach-Object { ConvertTo-MatchText ([string]$_) } | Where-Object { $_ })) {
        $p = $t.IndexOf($w, [StringComparison]::OrdinalIgnoreCase)
        if ($p -lt 0) { continue }
        if ($t.Substring($p + $w.Length) -match $notTitle) { continue }
        $res.Kind = 'invoice'; $res.Word = $w
        return $res
    }
    $bestW = ''
    foreach ($w in @(@($Flow.OtherDocTypes) + @($Flow.OtherDocFileWords) + @($TitleOtherExtra) | ForEach-Object { ConvertTo-MatchText ([string]$_) } | Where-Object { $_ })) {
        $p = $t.IndexOf($w, [StringComparison]::OrdinalIgnoreCase)
        if ($p -lt 0) { continue }
        if ($t.Substring($p + $w.Length) -match $notTitle) { continue }
        if ($w.Length -gt $bestW.Length) { $bestW = $w }
    }
    if ($bestW) { $res.Kind = 'other'; $res.Word = $bestW }
    return $res
}

# 1ページ分の「大きな文字の行」（タブ区切り・大きい順）から、書類の種類を表す見出し（請求書・注文請書など）を選ぶ。なければ ''
function Get-PageTitle {
    param([string]$Candidates)
    foreach ($c in @(([string]$Candidates) -split "`t")) {
        if ($c -and (Get-TitleType $c).Kind) { return [string]$c }
    }
    return ''
}

# 文字認識の結果（1ページ分）から、上のほうにある「大きな文字の行」を集める（大きい順に6つまで、タブ区切り）。
#   どれが書類の見出しかは、あとで Get-PageTitle で選ぶ（言葉の一覧を変えても、読み直さずにすむように）
function Get-OcrTitleLine {
    param($Result, [double]$PageHeight)
    if ($PageHeight -le 0) { return '' }
    # 行ごとに、文字（位置・高さ）を集める
    $lines = @()
    foreach ($ln in $Result.Lines) {
        $ws = @()
        foreach ($w in $ln.Words) {
            $r = $w.BoundingRect
            $ws += [pscustomobject]@{ Text = [string]$w.Text; X = [double]$r.X; Y = [double]$r.Y; H = [double]$r.Height }
        }
        if ($ws.Count -eq 0) { continue }
        $hs = @($ws | ForEach-Object { $_.H } | Sort-Object)
        $lines += [pscustomobject]@{ Words = $ws; H = [double]$hs[[int][Math]::Floor(($hs.Count - 1) / 2)]; Chars = ((@($ws | ForEach-Object { $_.Text }) -join '').Length) }
    }
    if ($lines.Count -lt 3) { return '' }
    # 本文の文字の高さ（4文字以上ある行の、高さの真ん中の値）
    $bodyHs = @($lines | Where-Object { $_.Chars -ge 4 } | ForEach-Object { $_.H } | Sort-Object)
    if ($bodyHs.Count -lt 3) { return '' }
    $body = [double]$bodyHs[[int][Math]::Floor(($bodyHs.Count - 1) / 2)]
    if ($body -le 0) { return '' }
    $cands = @()
    foreach ($ln in $lines) {
        # その行の中の、大きな文字だけをつなげる（同じ行の右に、小さな文字で番号などが続いていることがあるため）
        $big = @($ln.Words | Where-Object { $_.H -ge ($body * $TitleSizeRatio) -and ($_.Y + $_.H / 2) -le ($PageHeight * $TitleTopRatio) } | Sort-Object X)
        if ($big.Count -eq 0) { continue }
        $txt = ConvertTo-MatchText ((@($big | ForEach-Object { $_.Text }) -join ''))
        $txt = $txt -replace "`t", ''
        if ($txt.Length -lt 2 -or $txt.Length -gt 16) { continue }
        $bh = @($big | ForEach-Object { $_.H } | Sort-Object)
        $cands += [pscustomobject]@{ Text = $txt; H = [double]$bh[[int][Math]::Floor(($bh.Count - 1) / 2)] }
    }
    if ($cands.Count -eq 0) { return '' }
    return (@($cands | Sort-Object H -Descending | Select-Object -First 6 | ForEach-Object { $_.Text }) -join "`t")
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
        # 大きな見出し（あれば）を控える
        $script:LastTitle = ''
        if ($UseTitle) { try { $script:LastTitle = [string](Get-OcrTitleLine $res ([double]$tf.ScaledHeight)) } catch { $script:LastTitle = '' } }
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
    $script:PageTitles = @()     # ページごとの、大きな見出し
    $sf = Wait-WinRt ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
    if ($Kind -ne 'PDF') {
        $stream = Wait-WinRt ($sf.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        try {
            $imgText = Read-OcrStream $stream
            $script:PageTitles += [string]$script:LastTitle
            return $imgText
        } finally { $stream.Dispose() }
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
            $script:PageTitles += [string]$script:LastTitle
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
    '(?<![A-Za-z\d])R(?<r>\d{1,2})[/.\-](?<m>\d{1,2})[/.\-](?<d>\d{1,2})(?!\d)',
    '(?<!\d)(?<yy>\d{1,2})年(?<m>\d{1,2})月(?<d>\d{1,2})日'
)
# 日付の一致から年を決める。年が2けた（yy）のときは、令和か西暦の下2けたのうち、受信した年に近いほう。決められなければ 0
function Get-MatchYear {
    param($Match, [datetime]$Received)
    if ($Match.Groups['y'].Success) { return (ConvertTo-Int $Match.Groups['y'].Value) }
    if ($Match.Groups['yy'].Success) {
        $n = ConvertTo-Int $Match.Groups['yy'].Value
        foreach ($c in @((2018 + $n), (2000 + $n))) { if ([Math]::Abs($c - $Received.Year) -le 1) { return $c } }
        return 0
    }
    if ($Match.Groups['r'].Value -eq '元') { return 2019 }
    return (2018 + (ConvertTo-Int $Match.Groups['r'].Value))
}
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
            $y = Get-MatchYear $m $Received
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

# 年月日を読み取れないときの次の手：「○年○月分」「○月度」などから、請求の月だけを読み取る。
# 戻り値はその月の1日。読み取り方は $script:LastMonthSource（年月のみ／月のみ）に入る
function Find-InvoiceMonth {
    param([string]$Text, [datetime]$Received)
    $script:LastMonthSource = ''
    $t = ConvertTo-MatchText $Text
    if (-not $t) { return $null }
    $labels   = @($Config.InvoiceDate.Labels | ForEach-Object { ConvertTo-MatchText $_ } | Where-Object { $_ })
    $excludes = @($Config.InvoiceDate.ExcludeLabels | ForEach-Object { ConvertTo-MatchText $_ } | Where-Object { $_ })
    $recvIndex = $Received.Year * 12 + $Received.Month
    $cands = @()
    # 年と月（後ろに日が続かないもの）
    foreach ($p in @('(?<![\d\-/.])(?<y>20\d{2})年(?<m>\d{1,2})月(?!\d)', '令和(?<r>\d{1,2}|元)年(?<m>\d{1,2})月(?!\d)', '(?<![A-Za-z\d])R(?<r>\d{1,2})[年.](?<m>\d{1,2})月(?!\d)')) {
        foreach ($m in [regex]::Matches($t, $p)) {
            if ($m.Groups['y'].Success) { $y = ConvertTo-Int $m.Groups['y'].Value }
            else {
                if ($m.Groups['r'].Value -eq '元') { $rr = 1 } else { $rr = ConvertTo-Int $m.Groups['r'].Value }
                $y = 2018 + $rr
            }
            $mo = ConvertTo-Int $m.Groups['m'].Value
            if ($mo -lt 1 -or $mo -gt 12) { continue }
            $diff = ($y * 12 + $mo) - $recvIndex
            if ($diff -lt -2 -or $diff -gt 0) { continue }   # 受信した月と、その前2か月までを請求の月とみなす
            $from = [Math]::Max(0, $m.Index - 12)
            $ctx = $t.Substring($from, $m.Index - $from)
            if (Test-ContainsAny $ctx $excludes) { continue }
            $end = $m.Index + $m.Length
            $tail = $t.Substring($end, [Math]::Min(3, $t.Length - $end))
            $rank = 2
            if ($tail -match '^(分|度|末日?締|締)') { $rank = 0 } elseif (Test-ContainsAny $ctx $labels) { $rank = 1 }
            $cands += [pscustomobject]@{ Date = (Get-Date -Year $y -Month $mo -Day 1).Date; Pos = $m.Index; Rank = $rank; Source = '年月のみ' }
        }
    }
    if ($cands.Count -eq 0) {
        # 月だけ（「10月分」「10月度」）。年は受信日から決める
        foreach ($m in [regex]::Matches($t, '(?<!\d)(?<m>\d{1,2})月(?:分|度)')) {
            $mo = ConvertTo-Int $m.Groups['m'].Value
            if ($mo -lt 1 -or $mo -gt 12) { continue }
            $from = [Math]::Max(0, $m.Index - 12)
            if (Test-ContainsAny ($t.Substring($from, $m.Index - $from)) $excludes) { continue }
            foreach ($y in @($Received.Year, ($Received.Year - 1))) {
                $diff = ($y * 12 + $mo) - $recvIndex
                if ($diff -ge -2 -and $diff -le 0) {
                    $cands += [pscustomobject]@{ Date = (Get-Date -Year $y -Month $mo -Day 1).Date; Pos = $m.Index; Rank = 0; Source = '月のみ' }
                    break
                }
            }
        }
    }
    if ($cands.Count -eq 0) { return $null }
    $pick = @($cands | Sort-Object Rank, Pos) | Select-Object -First 1
    $script:LastMonthSource = [string]$pick.Source
    return $pick.Date
}

# 年月日も年月も読み取れないときの次の手：年のない「○月○日」。年は、受信日にいちばん近くなる年にする
function Find-YearlessDate {
    param([string]$Text, [datetime]$Received)
    $t = ConvertTo-MatchText $Text
    if (-not $t) { return $null }
    $labels   = @($Config.InvoiceDate.Labels | ForEach-Object { ConvertTo-MatchText $_ } | Where-Object { $_ })
    $excludes = @($Config.InvoiceDate.ExcludeLabels | ForEach-Object { ConvertTo-MatchText $_ } | Where-Object { $_ })
    $before = [int]$Config.InvoiceDate.UnlabeledMaxDaysBefore
    if ($before -le 0) { $before = 45 }
    $after = [int]$Config.InvoiceDate.UnlabeledMaxDaysAfter
    if ($after -le 0) { $after = 7 }
    # 年月日として読める日付の場所（その一部を、年のない日付として読み直さないため）
    $spans = @()
    foreach ($p in $DatePatterns) { foreach ($fm in [regex]::Matches($t, $p)) { $spans += [pscustomobject]@{ From = $fm.Index; To = ($fm.Index + $fm.Length) } } }
    $cands = @()
    foreach ($m in [regex]::Matches($t, '(?<![\d/.\-])(?<m>\d{1,2})月(?<d>\d{1,2})日')) {
        $mo = ConvertTo-Int $m.Groups['m'].Value
        $d  = ConvertTo-Int $m.Groups['d'].Value
        if ($mo -lt 1 -or $mo -gt 12 -or $d -lt 1 -or $d -gt 31) { continue }
        $pos = $m.Index
        if (@($spans | Where-Object { $pos -ge $_.From -and $pos -lt $_.To }).Count -gt 0) { continue }
        $from = [Math]::Max(0, $m.Index - 12)
        $ctx = $t.Substring($from, $m.Index - $from)
        if (Test-ContainsAny $ctx $excludes) { continue }
        $best = $null; $bestGap = 0
        foreach ($y in @(($Received.Year - 1), $Received.Year, ($Received.Year + 1))) {
            try { $dt = (Get-Date -Year $y -Month $mo -Day $d).Date } catch { continue }
            if ($dt.Month -ne $mo) { continue }   # 2月30日などはない日付
            $gap = ($dt - $Received.Date).TotalDays
            if ($null -eq $best -or [Math]::Abs($gap) -lt [Math]::Abs($bestGap)) { $best = $dt; $bestGap = $gap }
        }
        if ($null -eq $best) { continue }
        $cands += [pscustomobject]@{ Date = $best; Pos = $m.Index; Gap = $bestGap; Labeled = (Test-ContainsAny $ctx $labels) }
    }
    if ($cands.Count -eq 0) { return $null }
    $pick = @($cands | Where-Object { $_.Labeled -and [Math]::Abs($_.Gap) -le 100 } | Sort-Object Pos) | Select-Object -First 1
    if ($pick) { return $pick.Date }
    foreach ($c in @($cands | Sort-Object Pos)) { if ($c.Gap -ge (0 - $before) -and $c.Gap -le $after) { return $c.Date } }
    return $null
}

# 請求日を読み取れなかった理由（照合のときの調査用。日付の値そのものは出さない）
function Get-DateMissReason {
    param([string]$Text, [datetime]$Received)
    $t = ConvertTo-MatchText $Text
    if ($t.Length -lt 20) { return '添付の文字をほとんど読み取れていない' }
    $excludes = @($Config.InvoiceDate.ExcludeLabels | ForEach-Object { ConvertTo-MatchText $_ } | Where-Object { $_ })
    $labels = @($Config.InvoiceDate.Labels | ForEach-Object { ConvertTo-MatchText $_ } | Where-Object { $_ })
    $full = 0; $excluded = 0; $later = 0; $earlier = 0
    foreach ($p in $DatePatterns) {
        foreach ($m in [regex]::Matches($t, $p)) {
            $full++
            $from = [Math]::Max(0, $m.Index - 12)
            if (Test-ContainsAny ($t.Substring($from, $m.Index - $from)) $excludes) { $excluded++; continue }
            try {
                $y = Get-MatchYear $m $Received
                $dt = (Get-Date -Year $y -Month (ConvertTo-Int $m.Groups['m'].Value) -Day (ConvertTo-Int $m.Groups['d'].Value)).Date
                $gap = ($dt - $Received.Date).TotalDays
                if ([Math]::Abs($gap) -gt 400) { continue }
                if ($gap -gt 0) { $later++ } else { $earlier++ }
            } catch { }
        }
    }
    if ($full -gt 0) {
        if ($excluded -eq $full) { return '年月日はあるが、支払期限などの見出しの後の日付だけ' }
        $hasLabel = ''
        if (Test-ContainsAny $t $labels) { $hasLabel = '。「請求日」などの見出しは文中にある' }
        if ($later -gt 0 -and $earlier -eq 0) { return '年月日はあるが、受信日より8日以上あとの日付だけ（支払期限などの可能性）' + $hasLabel }
        if ($earlier -gt 0 -and $later -eq 0) { return '年月日はあるが、受信日より46日以上前の日付だけ' + $hasLabel }
        if ($earlier -gt 0 -and $later -gt 0) { return '年月日はあるが、受信日より46日以上前と、8日以上あとの日付だけ' + $hasLabel }
        return '年月日はあるが、ありえない日付か、1年以上離れた日付だけ' + $hasLabel
    }
    # 年と月だけの記載：なぜ月として使えなかったかを分ける
    $recvIndex = $Received.Year * 12 + $Received.Month
    $ymNotes = @{}
    foreach ($m in [regex]::Matches($t, '(?:(?<![\d\-/.])(?<y>20\d{2})|令和(?<r>\d{1,2}|元)|(?<![A-Za-z\d])R(?<r2>\d{1,2}))(?<sep>年|[/.\-])?(?<m>\d{1,2})月')) {
        if ($m.Groups['y'].Success) { $y = ConvertTo-Int $m.Groups['y'].Value }
        elseif ($m.Groups['r2'].Success) { $y = 2018 + (ConvertTo-Int $m.Groups['r2'].Value) }
        elseif ($m.Groups['r'].Value -eq '元') { $y = 2019 }
        else { $y = 2018 + (ConvertTo-Int $m.Groups['r'].Value) }
        $mo = ConvertTo-Int $m.Groups['m'].Value
        if ($mo -lt 1 -or $mo -gt 12) { continue }
        $diff = ($y * 12 + $mo) - $recvIndex
        $from = [Math]::Max(0, $m.Index - 12)
        if ($m.Groups['sep'].Value -ne '年') { $ymNotes['年の字がない形（2026/10月 など）'] = $true }
        elseif (Test-ContainsAny ($t.Substring($from, $m.Index - $from)) $excludes) { $ymNotes['支払期限などの見出しの後'] = $true }
        elseif ($diff -eq 1) { $ymNotes['受信した月の翌月'] = $true }
        elseif ($diff -gt 1) { $ymNotes['受信した月の2か月以上あと'] = $true }
        elseif ($diff -lt -2) { $ymNotes['受信した月の3か月以上前'] = $true }
        else { $ymNotes['条件に合うのに使われていない'] = $true }
    }
    if ($ymNotes.Count -gt 0) { return '年と月だけで日がない：' + ((@($ymNotes.Keys) | Sort-Object) -join '／') }
    if ($t -match '(?<![\d/.\-])\d{2}[/.\-]\d{1,2}[/.\-]\d{1,2}(?!\d)') { return '年が2けたの日付（26/10/31 のような形）' }
    $mdNotes = @{}
    foreach ($m in [regex]::Matches($t, '(?<m>\d{1,2})月(?<d>\d{1,2})日')) {
        $mo = ConvertTo-Int $m.Groups['m'].Value
        $d  = ConvertTo-Int $m.Groups['d'].Value
        if ($mo -lt 1 -or $mo -gt 12 -or $d -lt 1 -or $d -gt 31) { $mdNotes['ありえない月日'] = $true; continue }
        $from = [Math]::Max(0, $m.Index - 12)
        $prev = ''
        if ($m.Index -gt 0) { $prev = $t.Substring($m.Index - 1, 1) }
        if ($prev -match '[\d/.\-]') { $mdNotes['直前が数字や記号'] = $true; continue }
        if (Test-ContainsAny ($t.Substring($from, $m.Index - $from)) $excludes) { $mdNotes['支払期限などの見出しの後'] = $true; continue }
        $bestGap = $null
        foreach ($y in @(($Received.Year - 1), $Received.Year, ($Received.Year + 1))) {
            try { $dt = (Get-Date -Year $y -Month $mo -Day $d).Date } catch { continue }
            $gap = ($dt - $Received.Date).TotalDays
            if ($null -eq $bestGap -or [Math]::Abs($gap) -lt [Math]::Abs($bestGap)) { $bestGap = $gap }
        }
        if ($null -eq $bestGap) { $mdNotes['ありえない月日'] = $true }
        elseif ($bestGap -gt 7) { $mdNotes['受信日より8日以上あと'] = $true }
        elseif ($bestGap -lt -45) { $mdNotes['受信日より46日以上前'] = $true }
        elseif ($prev -eq '年') { $mdNotes['直前が「年」（年の数字を読めていない）'] = $true }
        else { $mdNotes['条件に合うのに使われていない'] = $true }
    }
    if ($mdNotes.Count -gt 0) { return '年のない日付だけ：' + ((@($mdNotes.Keys) | Sort-Object) -join '／') }
    if ($t -match '\d{1,2}月(分|度)') { return '月だけ（「○月分」「○月度」）' }
    return '日付らしい文字が見当たらない'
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

# 分類項目を外す（あれば true）。ツールが作ったコピーにだけ使う（元のメールには使わない）
function Remove-MailCategory {
    param($Item, [string]$Name)
    $list = @(Get-CategoryList ([string]$Item.Categories))
    if ($list -notcontains $Name) { return $false }
    $Item.Categories = (@($list | Where-Object { $_ -ne $Name }) -join ', ')
    $Item.Save()
    return $true
}

# 分類項目の名前を、くらべやすい形にする（空白や全角・半角の違い、終わりの「み」の有無は気にしない。例：「コピー済」と「コピー済み」）
function ConvertTo-TagKey {
    param([string]$Name)
    return ((ConvertTo-MatchText $Name) -replace 'み$', '')
}

# メールから、名前が合う分類項目だけを外す（ほかの分類項目は残す）。外した名前を返す。何も外さなければ、メールは保存しない
function Remove-MailTags {
    param($Item, [string[]]$Names)
    $keys = @{}
    foreach ($n in $Names) { if ($n) { $keys[(ConvertTo-TagKey ([string]$n))] = $true } }
    $list = @(Get-CategoryList ([string]$Item.Categories))
    $keep = @(); $gone = @()
    foreach ($c in $list) { if ($keys.ContainsKey((ConvertTo-TagKey ([string]$c)))) { $gone += [string]$c } else { $keep += [string]$c } }
    if ($gone.Count -eq 0) { return @() }
    $Item.Categories = ($keep -join ', ')
    $Item.Save()
    return $gone
}

# エラーの、いちばん元の原因の文（「…の呼び出し中に例外が発生しました: "…"」の、中の文）
function Get-ErrorText {
    param($ErrorRecord)
    $e = $null
    try { $e = $ErrorRecord.Exception } catch { $e = $null }
    if (-not $e) { return [string]$ErrorRecord }
    while ($e.InnerException) { $e = $e.InnerException }
    $m = ([string]$e.Message).Trim()
    if (-not $m) { $m = [string]$ErrorRecord.Exception.Message }
    return $m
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
                $res.Files += [pscustomobject]@{ Att = $null; Name = $inner; Kind = $kind; Temp = $out; Size = [double]$total; From = $ZipName; HasWord = $false; Date = $null; Company = ''; CompanyFrom = ''; Content = ''; DateMiss = ''; MonthDate = $null; MonthSource = ''; CompanyWeak = $false; CompanyAlt = ''; CompanyAltFrom = '' }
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
# --- 注文書のやりとりのメール（件名に「注文書」「注文請書」などがあり、「請求」がない）---
#   このメールに付いている、ファイル名が番号だけの添付（スキャンの連番など）は、注文請書のことが多い。
#   注文請書の用紙には「請求書」の文字が入っているため、中の文字だけでは請求書と見分けられない → 自動では処理せず「要確認」にする
#   （ファイル名に「請求」などの言葉がある添付は、これまでどおり）
$OrderSubjectWords = @('注文書', '注文請書', '請書', '発注書')
if ($null -ne $Flow.OrderSubjectWords) { $OrderSubjectWords = @($Flow.OrderSubjectWords | Where-Object { $_ } | ForEach-Object { [string]$_ }) }
# 件名が、注文書のやりとりのものなら、その言葉を返す（そうでなければ空）
function Get-OrderSubjectWord {
    param([string]$Subject)
    if ([string]::IsNullOrEmpty($Subject)) { return '' }
    $s = ConvertTo-MatchText $Subject
    if (Test-ContainsAny $s @($Flow.Keyword1 | ForEach-Object { ConvertTo-MatchText ([string]$_) } | Where-Object { $_ })) { return '' }
    foreach ($w in @($OrderSubjectWords | Sort-Object -Property Length -Descending)) {
        $ww = ConvertTo-MatchText ([string]$w)
        if ($ww -and $s.IndexOf($ww, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return [string]$w }
    }
    return ''
}
# ファイル名が番号だけか（スキャナーが付ける「20261214155546.pdf」「doc0432….pdf」など。何の書類か、名前からは分からない）
function Test-NumberOnlyName {
    param([string]$FileName)
    if ([string]::IsNullOrEmpty($FileName)) { return $false }
    $t = [string]$FileName
    $t = $t -replace '\.[A-Za-z0-9]{1,5}$', ''
    $t = $t.Normalize([Text.NormalizationForm]::FormKC)
    return ($t -match '^(?:scan|doc|img|image|スキャン)?[\d\W_]+$')
}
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

# --- 再送・訂正版への差し替え ---
#   同じ差出人から、あとで「再送」「訂正」などと書かれた同じ請求書が届いたときは、古いほうは格納せず、新しいほうだけにする
#   （古いメールは「スキップ」。すでに格納してある古いファイルは、消さずに「差し替え前」フォルダへ移す）
$ReplaceResent = $true
if ($null -ne $Flow.ReplaceResent) { $ReplaceResent = [bool]$Flow.ReplaceResent }
$ResendWords = @('再送', '再発行', '再提出', '訂正', '修正', '差替', '差し替え', '差しかえ', '改訂')
if ($Flow.ResendKeywords) { $ResendWords = @($Flow.ResendKeywords | Where-Object { $_ }) }
$ResendDays = 31
if ($Flow.ResendWithinDays) { $ResendDays = [int]$Flow.ResendWithinDays }
$ReplacedFolderName = '差し替え前'
if ($Sto.ReplacedFolder) { $ReplacedFolderName = [string]$Sto.ReplacedFolder }
# 件名・ファイル名の先頭の「再）」「【再】」「(再)」
$ResendLead = '(?i)^\s*(?:(?:RE|FW|FWD)\s*:\s*)*[\(【\[]?再[\)】\]]'

# 「再送」「訂正」などの言葉があるか
function Test-ResendMark {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return $false }
    $t = $Text.Normalize([Text.NormalizationForm]::FormKC)
    if ($t -match $ResendLead) { return $true }
    foreach ($w in $ResendWords) {
        if (-not $w) { continue }
        $ww = ([string]$w).Normalize([Text.NormalizationForm]::FormKC)
        if ($t.IndexOf($ww, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
    }
    return $false
}

# 同じ請求書かどうかを比べるための名前（「再送」「訂正」などの言葉・かっこ・空白を取り除いたもの）
function Get-ResendKey {
    param([string]$Name, [bool]$IsFile)
    if ([string]::IsNullOrEmpty($Name)) { return '' }
    $t = [string]$Name
    if ($IsFile) { try { $t = [IO.Path]::GetFileNameWithoutExtension($t) } catch { } }
    $t = $t.Normalize([Text.NormalizationForm]::FormKC)
    $t = $t -replace '(?i)^\s*(?:(?:RE|FW|FWD)\s*:\s*)+', ''
    $t = $t -replace '^\s*[\(【\[]?再[\)】\]]', ''
    foreach ($w in $ResendWords) {
        if (-not $w) { continue }
        $ww = ([string]$w).Normalize([Text.NormalizationForm]::FormKC)
        $t = $t -replace ([regex]::Escape($ww) + '(?:版|分|済み?)?'), ''
    }
    $t = $t -replace '\(\d\)\s*$', ''
    $t = $t -replace '[\s_\-\(\)\[\]【】「」『』<>.,、。:;!?・]', ''
    return $t.ToLower()
}

# --- 「再送」「訂正」の言葉がない出し直し ---
#   同じ差出人から、数日のうちに、ファイル名が「前の名前＋付け足し」の請求書が届いたとき（例：「請求書_INV-0001234567.pdf」→「請求書_INV-0001234567（1月末請求）.pdf」）
#   条件：前の名前に、6けた以上の番号（請求書の番号など。日付は数えない）が入っている／付け足しが「追加」「第2回」などではない
$ReissueDays = 10
if ($null -ne $Flow.ReissueWithinDays) { $ReissueDays = [int]$Flow.ReissueWithinDays }
# お知らせのメール（カードの支払い金額の確定など。添付・リンクなし）：メールだけコピーする（false にすると、前のとおり「要確認」）
$NoticeCopy = $true
if ($null -ne $Flow.NoticeCopyMailOnly) { $NoticeCopy = [bool]$Flow.NoticeCopyMailOnly }
# 文字を読み取れないスキャン：件名に「請求書」があり、添付が PDF 1 つのときは、請求書とみて処理する（false にすると、前のとおり「要確認」）
$UnreadableBySubject = $true
if ($null -ne $Flow.UnreadableBySubject) { $UnreadableBySubject = [bool]$Flow.UnreadableBySubject }
$UnreadableMaxChars = 600       # これより多く読み取れている添付は「読み取れない」とはみなさない（請求書でない書類のおそれ）
if ($null -ne $Flow.UnreadableMaxChars) { $UnreadableMaxChars = [int]$Flow.UnreadableMaxChars }
# リンクのメールのうち、「ほぼ請求書のリンク」と言えるか（照合の優先度を「高」にする）。当てはまれば、決め手の言葉を返す
#   件名に「請求」「帳票」があり（請求書・ご請求額・請求情報・Web帳票サービス など）、
#   登録・ログインの案内、注文の確認、契約、広告などの言葉がないもの
$LinkSubjectWords = @('請求', '帳票')
if ($null -ne $Flow.LinkSubjectWords) { $LinkSubjectWords = @($Flow.LinkSubjectWords | Where-Object { $_ } | ForEach-Object { [string]$_ }) }
$LinkSubjectExcludeWords = @('仮登録', '初期登録', '本登録', '登録完了', '会員登録', 'ログイン方法', 'ご利用時', '事前のご案内', 'ご注文', '注文書', '見積', '契約', '審査', 'キャンペーン', 'セミナー', 'メンテナンス', 'パスワード', 'アンケート')
if ($null -ne $Flow.LinkSubjectExcludeWords) { $LinkSubjectExcludeWords = @($Flow.LinkSubjectExcludeWords | Where-Object { $_ } | ForEach-Object { [string]$_ }) }
function Get-LinkSubjectWord {
    param([string]$Subject)
    if ([string]::IsNullOrEmpty($Subject)) { return '' }
    $t = ConvertTo-MatchText $Subject
    if (-not $t) { return '' }
    foreach ($w in $LinkSubjectExcludeWords) { $ww = ConvertTo-MatchText ([string]$w); if ($ww -and $t.IndexOf($ww, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return '' } }
    foreach ($w in $LinkSubjectWords) { $ww = ConvertTo-MatchText ([string]$w); if ($ww -and $t.IndexOf($ww, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return [string]$w } }
    return ''
}
# 返信のメール（件名の頭が RE:）か。上の2つの決まりは、返信のメールには使わない（やりとりの途中のメールを拾わないため）
function Test-ReplySubject {
    param([string]$Subject)
    if ([string]::IsNullOrEmpty($Subject)) { return $false }
    return [bool]($Subject.Normalize([Text.NormalizationForm]::FormKC) -match '^\s*(?:RE|返信)\s*:')
}
# 件名だけで請求書と言えるか：件名に「請求書」があり、ほかの書類の言葉（見積・注文書・請書・契約書 など）がなく、返信でもない
function Test-SubjectInvoice {
    param([string]$Subject)
    if ([string]::IsNullOrEmpty($Subject)) { return $false }
    if (Test-ReplySubject $Subject) { return $false }
    $t = ConvertTo-MatchText $Subject
    if (-not $t -or $t.IndexOf('請求書', [StringComparison]::Ordinal) -lt 0) { return $false }
    foreach ($w in @($OtherDocFileWords)) { if ($w -and $t.IndexOf((ConvertTo-MatchText ([string]$w)), [StringComparison]::Ordinal) -ge 0) { return $false } }
    return $true
}
function Test-ReissuePair {
    param($Fa, $Fb, $RowA, $RowB)
    if ($ReissueDays -le 0) { return $false }
    $ta = Get-RowTime $RowA
    $tb = Get-RowTime $RowB
    if ($ta -eq [datetime]::MinValue -or $tb -le $ta -or ($tb - $ta).TotalDays -gt $ReissueDays) { return $false }
    $ka = Get-ResendKey ([string]$Fa.OrgName) $true
    $kb = Get-ResendKey ([string]$Fb.OrgName) $true
    if (-not $ka -or -not $kb -or $kb.Length -le $ka.Length -or -not $kb.StartsWith($ka, [StringComparison]::Ordinal)) { return $false }
    # 番号：日付（20261130、2026年11月、261130 など）を除いて、6けた以上の数字が残るか
    $num = $ka -replace '20\d\d(?:0[1-9]|1[0-2])(?:[0-3]\d)?', ' '
    $num = $num -replace '(?<!\d)\d\d(?:0[1-9]|1[0-2])[0-3]\d(?!\d)', ' '
    if ($num -notmatch '\d{6,}') { return $false }
    # 付け足しが「追加」「別」「第2回」などのときは、別の請求書
    $extra = $kb.Substring($ka.Length)
    if ($extra -match '追加|別|その\d|第?\d+(?:回|期|号|次)') { return $false }
    return $true
}

# 一覧の行の受信日時（文字）を日時にする
function Get-RowTime {
    param($Row)
    try { return [datetime]::ParseExact([string]$Row.受信日時, 'yyyy/MM/dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) } catch { return [datetime]::MinValue }
}

# --- 会社名を決める：請求書の文字 → メール（差出人の名前・本文・件名）で確かめる → ハンコの色を消して読み直す ---
$StampRetry = $true
if ($null -ne $Flow.RetryWithoutStamp) { $StampRetry = [bool]$Flow.RetryWithoutStamp }
$RotateRetry = $true
if ($null -ne $Flow.RetryRotated) { $RotateRetry = [bool]$Flow.RetryRotated }
$RotateMaxChars = 400
if ($Flow.RetryRotatedMaxChars) { $RotateMaxChars = [int]$Flow.RetryRotatedMaxChars }
$script:StampReady = $null
$script:StampWarned = $false
$script:StampFailMails = @{}     # 画像を直して読み直せなかったメール（同じメールは1回だけ知らせる）
$script:NowMailLabel = ''        # いま調べているメール（知らせに出すため）
$script:NowAttName = ''          # いま読んでいる添付の名前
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
        $failKey = [string]$script:NowMailLabel + '|' + [string]$script:NowAttName
        if (-not $script:StampFailMails.ContainsKey($failKey)) {
            $script:StampFailMails[$failKey] = $true
            if (-not $script:StampWarned) {
                $script:StampWarned = $true
                Write-Host '※ 画像を直して読み直すこと（ハンコの色を消す・向きを変える）ができない添付がありました。はじめに読み取った文字だけで判定して、そのまま続けます。' -ForegroundColor Yellow
            }
            $what = '（どのメールかは不明）'
            if ($script:NowMailLabel) { $what = [string]$script:NowMailLabel }
            if ($script:NowAttName) { $what += ' ／ 添付：' + [string]$script:NowAttName }
            Write-Host ('    ・' + $what) -ForegroundColor Yellow
            Write-Host ('        わけ：' + $_.Exception.Message) -ForegroundColor DarkYellow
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
    $script:RotateInfo = ''
    if (-not $RotateRetry) { return '' }
    $best = ''; $bestLen = 0; $wordText = ''; $wordLen = 0
    foreach ($mode in @('rot90', 'rot270', 'rot180')) {
        $t = ''
        try { $t = [string](Get-StampFreeText $Path $Kind $mode) } catch { $t = '' }
        $len = (ConvertTo-MatchText $t).Length
        if ($len -gt $bestLen) { $best = $t; $bestLen = $len }
        # 向きを変えたら「請求」の文字が読めた → その向きが正しい
        if ($len -gt $wordLen -and (Test-ContainsAny $t $Flow.Keyword1)) { $wordText = $t; $wordLen = $len }
    }
    $script:RotateInfo = "向きを変えて読み直し：最大 $bestLen 文字"
    if ($wordText) { return $wordText }
    if ($bestLen -ge [Math]::Ceiling($BaseLength * 1.5) -and $bestLen -ge ($BaseLength + 50)) { return $best }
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
$ContentLead  = '^(?:\((?:仮称?|仮|正式名称?|正式|略称|通称)\)|仮称|(?:令和|平成|R)\d{1,2}年度?|20\d\d年度?|\d{1,2}月(?:分|度|末締め?|末〆|締め?|〆)?|御請求書|ご請求書|請求書|御請求|ご請求|(?:' + $Prefectures + ')(?:[^市区町村]{1,5}[市町村])?|(?:' + $BigCities + ')市[^市区]{1,4}区|[:\-_・~「『【\[])'
$ContentTrail = '(?:' + $ContentWorkWords + '|\d{1,2}月(?:分|度)?|(?:令和|平成|R)?\d{1,4}年度?|第?\d+[回期次]|分|[:\-_・~」』】\]]|\([^()]{0,10}\))$'

# 内容として使わない言葉：用紙の見出し（見出しの隣の見出しを拾ったもの）、それだけでは何のことか分からない言葉
$ContentNotName = '(?:金額|番号|会社名|社名|期限|期日|場所|住所|電話|振込先|口座|合計|小計|消費税|税込|税抜|備考|摘要|数量|単価|品名|内訳|明細|担当者?|発行日|請求日|日付|支払|納期|工期|氏名|名称|TEL|FAX)$|^(?:工場|倉庫|事務所|店舗|住宅|本社|支店|現場|建物|先行|事後|事前|差額|追加|訂正|再送|出来高|常用|契約分?|契約外|雑|その他|一式|工事|作業)+$'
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
    if ($Value -match '^[\(\[][^\(\)\[\]]*[\)\]]$') { return $false }      # 「(正式名)」のように、かっこ書きだけのもの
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
    $s = $s -replace '^[株有](?=[ァ-ヶーA-Za-z])', ''     # 「(株)〇〇」のかっこが読み取れずに残った「株」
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
            $v = ($v -replace '^\((?:正式名称?|正式|略称|通称)\)\s*', '')   # 見出しに付いた「(正式名)」などは、値ではない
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

# 最後の手がかり：ほかの方法で内容が決まらないときだけ使う（人が入力した文字なので、読み違いはない）
#   ファイル名：区切り（_ や空白）で分けた言葉のうち、番号・日付・金額・会社名・「請求書」などを除いて残った言葉
#       例：「1234567_20261130_㈱〇〇建設_〇〇市場.pdf」→「〇〇市場」／「請求書_20261130_株式会社〇〇_AI研修_ABC-001.pdf」→「AI研修」
#   件名      ：頭の【請求書送付】【ご請求】などのすぐあとの言葉、「〇〇のご請求」の〇〇
#       例：「【請求書送付】サービス利用料金」→「サービス利用料金」／「〇〇御中 材料試験のご請求」→「材料試験」
$LeftoverSkipWords = '明細|内訳|伝票|納品|領収|保証|出来高|御中|各位|添付|スキャン|scan|image|img|doc|pdf|コピー|写し|控え|原本|最新|修正|訂正|再送|差し替え|差替'
function Find-LeftoverContent {
    param([string]$Text, [bool]$IsFile)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $t = $Text.Normalize([Text.NormalizationForm]::FormKC)
    $cands = New-Object System.Collections.Generic.List[string]
    if ($IsFile) {
        $t = $t -replace '\.[A-Za-z0-9]{1,5}$', ''
        $t = $t -replace '[¥\\]?\d[\d,]*円', ' '
        # かっこの中の空白は詰める（「〇〇(新規施設 △△)基新」を1つの言葉として扱う）
        $t = [regex]::Replace($t, '\([^()]*\)', { param($m) ($m.Value -replace '\s+', '') })
        foreach ($w in @($t -split '[\s_【】「」『』<>,、。:;/\\|]+')) { if ($w) { $cands.Add([string]$w) } }
    } else {
        $t = $t -replace '^(?:\s*(?:RE|FW|FWD)\s*:\s*)+', ''
        $m = [regex]::Match($t, '^\s*【[^】]*請求[^】]*】\s*(?<v>[^【(]{2,30})')
        if ($m.Success) { $cands.Add(([string]$m.Groups['v'].Value).Trim()) }
        # 件名の「〇〇のご請求」「〇〇ご請求分」の〇〇
        foreach ($w in @($t -split '[\s_【】「」『』<>,、。:;/\\|()]+')) {
            if ($w -and $w -match '.{2,}?(?:の)?(?:御|ご)?請求(?:書|分)?(?:の件|について|です)?$') { $cands.Add([string]$w) }
        }
    }
    foreach ($raw in $cands) {
        $v = [string]$raw
        if ($v -match ('(?:' + $CorpForm + ')')) { continue }                       # 会社の名前
        if ($v -match '(?:御中|様|殿)$') { continue }                               # あて先
        $own = $false
        $vm = ConvertTo-MatchText $v
        foreach ($oc in $OwnCores) { if ($oc -and $vm -and ($vm.Contains([string]$oc))) { $own = $true } }
        if ($own) { continue }
        $v = $v -replace '(?:の)?(?:御|ご)?請求(?:書|分)?(?:の件|について|です)?$', ''
        $v = $v -replace '^(?:御|ご)?請求書?', ''
        $v = $v.Trim(' ', '-', '・', '_')
        if ($v.Length -lt 2) { continue }
        if ($v -match '^[\x00-\x7F]+$') { continue }                               # 英数字・記号だけ（番号や、スキャンの名前）
        if ($v -match '^[\d\W年月日分度末締〆RHS令和平成]+$') { continue }          # 日付・月だけ
        if (($v.Split('(').Count) -ne ($v.Split(')').Count)) { continue }
        if ($v -match $GenSkipWords -or $v -match $LeftoverSkipWords) { continue }
        $isOther = $false
        foreach ($ow in $OtherDocFileWords) { if ($ow -and $v.Contains([string]$ow)) { $isOther = $true } }
        if ($isOther) { continue }
        $c = Get-ShortContent $v
        if (-not (Test-ContentOk $c)) { continue }
        if ($c -match ('^(?:' + $ContentWorkWords + '|・)+$')) { continue }
        if ($c -match $GenSkipWords -or $c -match $LeftoverSkipWords) { continue }
        if ($c.Length -gt $ContentMaxLen) { $c = $c.Substring(0, $ContentMaxLen) }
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
    if ($c) { return $c }
    # 5) 最後の手がかり：元のファイル名に残る言葉 → 件名の【請求書送付】のあとの言葉
    try { $c = Find-LeftoverContent $FileName $true } catch { $c = '' }
    if ($c) { return $c }
    try { $c = Find-LeftoverContent $Subject $false } catch { $c = '' }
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

# --- 1通のメールの中で、格納するファイル名が同じになる添付を、元のファイル名の言葉で区別する ---
#   例：元のファイル名が「〇〇民泊 置床工事 ご請求書.pdf」「〇〇民泊 内装工事 ご請求書.pdf」のとき
#       「会社　〇〇民泊　置床工事.pdf」「会社　〇〇民泊　内装工事.pdf」にする（何もしないと、同じ名前に「_2」が付くだけになる）
$DistinctNames = $true
if ($null -ne $Config.FileName -and $null -ne $Config.FileName.DistinctNames) { $DistinctNames = [bool]$Config.FileName.DistinctNames }
$NameWordTrail = '(?:の)?(?:御|ご)?請求(?:書|分)?$'
# 元のファイル名を、言葉に分ける（タブ区切りで返す）。「請求書」や、数字だけのもの（スキャンの連番など）は除く
function Get-NameWords {
    param([string]$FileName)
    if ([string]::IsNullOrEmpty($FileName)) { return '' }
    $t = [string]$FileName
    $t = $t -replace '\.[A-Za-z0-9]{1,5}$', ''
    $t = $t.Normalize([Text.NormalizationForm]::FormKC)
    # 金額（「1,234,500円」「¥98,000」など）は、区別の言葉に使わない（コンマで切れて「500円」だけが残るため）
    $t = $t -replace '[¥\\]?\d[\d,]*円', ' '
    $t = $t -replace '¥\d[\d,]*', ' '
    $words = @()
    foreach ($w in @($t -split '[\s_\-\(\)\[\]【】「」『』<>・,、。:;/\\|]+')) {
        $v = [string]$w
        $v = $v -replace '^(?:御|ご)?請求書?', ''
        $v = $v -replace $NameWordTrail, ''
        if ($v.Length -lt 2) { continue }
        if ($v -match '^[\d\W]+$') { continue }
        if ($words -notcontains $v) { $words += $v }
    }
    return ($words -join "`t")
}
function Set-DistinctNames {
    param($Row)
    if (-not $DistinctNames) { return }
    $files = @($Row.Files)
    if ($files.Count -lt 2) { return }
    $oldJoined = (@($files | ForEach-Object { [string]$_.Name }) -join ' / ')
    $changed = $false
    foreach ($g in @($files | Group-Object { ([string]$_.Name).ToLower() })) {
        if ($g.Count -lt 2) { continue }
        $members = @($g.Group | ForEach-Object { $_ })
        # それぞれの元のファイル名の言葉と、その言葉が出てくる添付の数
        $lists = @{}
        $countOf = @{}
        for ($i = 0; $i -lt $members.Count; $i++) {
            $ws = @(([string](Get-NameWords ([string]$members[$i].OrgName))) -split "`t" | Where-Object { $_ })
            $lists[$i] = ($ws -join "`t")
            foreach ($w in $ws) { if ($countOf.ContainsKey($w)) { $countOf[$w] = [int]$countOf[$w] + 1 } else { $countOf[$w] = 1 } }
        }
        $used = @{}
        for ($i = 0; $i -lt $members.Count; $i++) {
            $f = $members[$i]
            $comp = ConvertTo-MatchText (Get-CompanyShort ([string]$f.Company))
            $cont = ConvertTo-MatchText ([string]$f.Content)
            $keep = @()
            foreach ($w0 in @(([string]$lists[$i]) -split "`t" | Where-Object { $_ })) {
                $w = [string]$w0
                if ([int]$countOf[$w] -ge $members.Count) { continue }     # どの添付にもある言葉は、区別にならない
                $wm = ConvertTo-MatchText $w
                if (-not $wm) { continue }
                if ($comp -and ($comp.Contains($wm) -or $wm.Contains($comp))) { continue }   # 会社名は、もう名前に入っている
                if ($cont -and $cont.Contains($wm)) { continue }                              # 内容（〇〇様邸 など）も、もう入っている
                if ($cont -and $wm.Contains($cont)) {
                    # 「〇〇様邸置床工事」のように、内容とつながっているときは、内容より後ろだけを使う
                    $wm = ($wm.Replace($cont, '')) -replace $NameWordTrail, ''
                    if ($wm.Length -lt 2) { continue }
                    if ($wm -match '^(?:計画|工事|新築工事|改修工事|改装工事|増築工事|の件|の分)$') { continue }   # これだけでは、何の区別にもならない
                    $w = $wm
                }
                $keep += $w
            }
            if ($keep.Count -eq 0) { continue }
            $tag = ($keep -join '')
            if ($tag.Length -gt $ContentMaxLen) { $tag = $tag.Substring(0, $ContentMaxLen) }
            if ($used.ContainsKey($tag)) { continue }
            $used[$tag] = $true
            $old = [string]$f.Name
            $ext = ''
            $mx = [regex]::Match($old, '\.[A-Za-z0-9]{1,5}$')
            if ($mx.Success) { $ext = [string]$mx.Value }
            $nameBase = $old.Substring(0, $old.Length - $ext.Length)
            $f.Name = Get-SafeFileName ($nameBase + $NameSep + $tag + $ext)
            $changed = $true
        }
    }
    if (-not $changed) { return }
    $newJoined = (@($files | ForEach-Object { [string]$_.Name }) -join ' / ')
    $txt = [string]$Row.格納するファイル名
    if ($txt.StartsWith($oldJoined, [StringComparison]::Ordinal)) { $txt = $newJoined + $txt.Substring($oldJoined.Length) } else { $txt = $newJoined }
    $Row.格納するファイル名 = $txt + '（同じ名前になる添付は、元のファイル名の言葉を足して区別しています）'
}

function ConvertTo-HtmlText { param($s) return [System.Net.WebUtility]::HtmlEncode([string]$s) }

# 一覧を HTML と CSV に書き出す
# 一覧からメールを開くためのリンク（未処理チェックのときに自動で登録する seikyumail: の形。中身は Outlook でのメールの場所を表す英数字だけ）
function Get-MailHref {
    param($Row)
    $eid = [string]$Row.EntryID
    if ($eid -notmatch '^[0-9A-Fa-f]{16,2000}$') { return '' }
    $sid = [string]$Row.StoreID
    if ($sid -match '^[0-9A-Fa-f]{16,4000}$') { return ('seikyumail:' + $eid + '.' + $sid) }
    return ('seikyumail:' + $eid)
}
# 一覧の「番号」のマス
function Get-NoCell {
    param($Row, $NoMap, [string]$Href)
    $eid = [string]$Row.EntryID
    if (-not $eid -or -not $NoMap.ContainsKey($eid)) { return '<td class="no"></td>' }
    $n = [string]$NoMap[$eid]
    if ($Href) { return "<td class=""no""><a href=""$Href"">$n</a></td>" }
    return "<td class=""no"">$n</td>"
}

# 一覧の絞り込みに使う値（列ごと）
# --- 人がもう処理したメールかどうか（一覧の「人の処理」の列。表示のためだけで、判定には使わない） ---
#   済み        ：人の控えのフォルダ（Check.Folder）に同じメールがある
#   分類項目だけ：元のメールに、人が付ける分類項目（Check.DoneCategories）はあるが、控えのフォルダにはない
#                 （注文請書や契約書など、請求書ではないメールにも付いていることがあるため、「済み」とは分ける）
#   まだ        ：どちらでもない
# 未処理チェックが、リンクの請求書・要確認のメールをコピーするフォルダの名前（コピー先の中に作る。空にすると、その種類はコピーしない）
$WatchLinkFolder = 'リンクの請求書'
$WatchCheckFolder = '要確認'
try { if ($Config.Watch -and ($Config.Watch.PSObject.Properties.Name -contains 'LinkFolderName')) { $WatchLinkFolder = ([string]$Config.Watch.LinkFolderName).Trim() } } catch { }
try { if ($Config.Watch -and ($Config.Watch.PSObject.Properties.Name -contains 'CheckFolderName')) { $WatchCheckFolder = ([string]$Config.Watch.CheckFolderName).Trim() } } catch { }
$ToolOnlyFolders = @()
if ($Watch) { $ToolOnlyFolders = @(@($WatchLinkFolder, $WatchCheckFolder) | Where-Object { $_ }) }
$HumanDoneCategories = @()
try { if ($Config.Check -and ($Config.Check.PSObject.Properties.Name -contains 'DoneCategories')) { $HumanDoneCategories = @($Config.Check.DoneCategories | Where-Object { $_ } | ForEach-Object { [string]$_ }) } } catch { $HumanDoneCategories = @() }
# コピーしたメールから外す分類項目（元のメールに人が付けた「コピー済み」のしるしなど。コピーには付けたままにしない）
#   Outlook.CopyRemoveCategories。書いていなければ、Check.DoneCategories と同じ
$CopyDropCategories = @($HumanDoneCategories)
try { if ($Olk -and ($Olk.PSObject.Properties.Name -contains 'CopyRemoveCategories')) { $CopyDropCategories = @($Olk.CopyRemoveCategories | Where-Object { $_ } | ForEach-Object { [string]$_ }) } } catch { }
function Get-HumanState {
    param($Row, $Human, [bool]$Known)
    $mid = [string]$Row.MessageId
    if ($Human -and $mid -and $Human.ContainsKey($mid)) {
        $fd = [string]$Human[$mid].Folder
        if ($fd) { return "済み（控え「$fd」）" }
        return '済み（控え）'
    }
    if ($HumanDoneCategories.Count -gt 0) {
        foreach ($c in @(([string]$Row.分類項目) -split '\s*[,;、]\s*' | Where-Object { $_ })) {
            if ($HumanDoneCategories -contains [string]$c) {
                if ($Known) { return '分類項目だけ（控えにない）' }
                return "済み（分類項目「$c」）"      # 控えのフォルダを読めなかったとき
            }
        }
    }
    if ($Known -or $HumanDoneCategories.Count -gt 0) { return 'まだ' }
    return ''
}
# 画面に出す、人の処理の件数（「人が処理済み 75 件／人はまだ 61 件」）
function Get-HumanCountText {
    param($Rows)
    $d = 0; $y = 0; $c = 0
    foreach ($r in $Rows) { $v = [string]$r.人の処理; if ($v.StartsWith('済み')) { $d++ } elseif ($v.StartsWith('まだ')) { $y++ } elseif ($v.StartsWith('分類項目だけ')) { $c++ } }
    if (($d + $y + $c) -eq 0) { return '' }
    $t = "人が処理済み $d 件／人はまだ $y 件"
    if ($c -gt 0) { $t += "／分類項目だけ（控えにない） $c 件" }
    return $t
}
# 人の控えのフォルダを読む（読むだけ）。識別番号（Message-ID）→ 内容
function Read-HumanCopies {
    param($Ns, [string]$Mailbox, [datetime]$Since, [bool]$Must)
    $res = @{}
    $path = ''
    try { $path = [string]$Config.Check.Folder } catch { $path = '' }
    if (-not $path) { if ($Must) { throw '人が処理したメールのフォルダが、設定にありません（config.json の Check の Folder）。' }; return $null }
    $root = Get-OutlookFolderByPath $Ns $Mailbox $path $false
    if (-not $root) { if ($Must) { throw "人が処理したメールのフォルダが見つかりません: $path" }; return $null }
    $flt = "[ReceivedTime] >= '" + $Since.ToString('g') + "'"
    foreach ($folder in (Get-AllFolders $root $true)) {
        # ツールが「リンクの請求書」「要確認」のメールを入れるフォルダは、人が処理した控えには数えない
        if (@($ToolOnlyFolders) -contains [string]$folder.Name) { continue }
        try { $its = $folder.Items.Restrict($flt) } catch { $its = $folder.Items }
        foreach ($ci in $its) {
            try {
                if ($ci.Class -ne 43) { continue }
                $rt = [datetime]$ci.ReceivedTime
                if ($rt -lt $Since) { continue }
                $mid = Get-MessageId $ci
                if (-not $res.ContainsKey($mid)) {
                    $res[$mid] = [pscustomobject]@{ Folder = [string]$folder.Name; Subject = [string]$ci.Subject; Sender = [string]$ci.SenderName; Received = $rt; Categories = [string]$ci.Categories; Found = $false; SenderAdr = '' }
                    try { $res[$mid].SenderAdr = ([string](Get-SenderSmtp $ci)).ToLower().Trim() } catch { }
                }
            }
            finally { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ci) } catch { } }
        }
    }
    return $res
}

# ---- 保存もれの確認（-StoreCheck）で使う道具。保存先のフォルダは読むだけで、何も変えない ----
# 保存先の中で、中身（大きさと指紋）が同じファイルを全部探す。指紋は、大きさが同じファイルだけ計算する
function Find-StoredSame {
    param([string]$Hash, [long]$Size, $BySize, $HashCache)
    $res = @()
    if (-not $Hash) { return $res }
    $k = [string]$Size
    if (-not $BySize.ContainsKey($k)) { return $res }
    foreach ($sf in $BySize[$k]) {
        $fp = [string]$sf.FullName
        if (-not $HashCache.ContainsKey($fp)) { try { $HashCache[$fp] = [string](Get-FileSha256 $fp) } catch { $HashCache[$fp] = '' } }
        if ($HashCache[$fp] -eq $Hash) { $res += $sf }
    }
    return $res
}
# 保存先の中で、ファイル名に会社名が入っているファイルを探す（目安。3つまで）
#   Same  ：同じ月のフォルダにあり、メールの受信より後に入ったファイル
#   Taken ：同じ月のフォルダにあるが、ほかのメールの添付と中身が同じファイル（Skip。再送で差し替えたときなど）
#   Other ：別の月のフォルダにあり、メールの受信より後に入ったファイル（参考）
#   差し替え前のフォルダ（old など）のファイルは、数えない
function Find-StoredByName {
    param([string[]]$Names, [datetime]$After, $NameList, [int]$Month = 0, $Skip = $null)
    $same = @(); $taken = @(); $other = @()
    $use = @($Names | Where-Object { $_ -and ([string]$_).Length -ge 2 })
    if ($use.Count -gt 0) {
        foreach ($e in $NameList) {
            if ($e.Old) { continue }
            $hit = $false
            foreach ($n in $use) {
                if ($e.Text -and $e.Text.IndexOf([string]$n, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $hit = $true; break }
            }
            if (-not $hit) { continue }
            $late = ($After -eq [datetime]::MinValue -or $e.When -ge $After.AddDays(-1))
            if ($Month -gt 0 -and $e.Month -gt 0 -and $e.Month -ne $Month) { if ($late -and $other.Count -lt 3) { $other += $e.File }; continue }
            if ($Skip -and $Skip.ContainsKey([string]$e.File.FullName)) {
                # 月がわかるときは、その月のフォルダのファイル全部。わからないときは、受信より後に入ったファイルだけ
                if (($Month -gt 0 -or $late) -and $taken.Count -lt 3) { $taken += $e.File }
                continue
            }
            if (-not $late) { continue }
            if ($same.Count -lt 3) { $same += $e.File }
        }
    }
    return [pscustomobject]@{ Same = $same; Taken = $taken; Other = $other }
}
# 保存先のファイルが、差し替え前のファイルを入れるフォルダ（old など）の中にあるか
function Test-StoreOld {
    param($File, [string]$Root, [string[]]$OldNames)
    $parts = @((Get-StoreRel $File $Root) -split '[\\/]')
    for ($i = 0; $i -lt ($parts.Count - 1); $i++) { foreach ($o in $OldNames) { if ($o -and ([string]$parts[$i]) -ieq [string]$o) { return $true } } }
    return $false
}
# 保存先のファイルが入っている月のフォルダ（「11月」なら 11。わからなければ 0）
function Get-StoreMonth {
    param($File, [string]$Root)
    $parts = @((Get-StoreRel $File $Root) -split '[\\/]')
    for ($i = $parts.Count - 2; $i -ge 0; $i--) {
        $m = [regex]::Match([string]$parts[$i], '(?<!\d)(\d{1,2})\s*月')
        if ($m.Success) { return [int]$m.Groups[1].Value }
    }
    return 0
}
# このメールの会社名の候補（ファイル名と見比べる形にしたもの）
function Get-RowCompanyCores {
    param($Row)
    $res = @()
    foreach ($f in @($Row.Files)) { if ($f.Company) { try { $res += (ConvertTo-MatchText (Get-CompanyShort ([string]$f.Company))) } catch { } } }
    try { $v = Find-VendorBySender ([string]$Row.SenderAdr); if ($v -and $v.Name) { $res += (ConvertTo-MatchText (Get-CompanyShort ([string]$v.Name))) } } catch { }
    try { foreach ($c in @(Get-MailCompanyNames ([string]$Row.差出人) '' ([string]$Row.件名))) { if ($c.Core) { $res += (ConvertTo-MatchText ([string]$c.Core)) } } } catch { }
    return @($res | Where-Object { $_ } | Select-Object -Unique)
}
# 保存先のフォルダから見た、ファイルの場所
function Get-StoreRel {
    param($File, [string]$Root)
    $fp = [string]$File.FullName
    $r = ([string]$Root).TrimEnd('\', '/')
    if ($fp.StartsWith($r, [StringComparison]::OrdinalIgnoreCase)) { return $fp.Substring($r.Length).TrimStart('\', '/') }
    return $fp
}

function Get-FilterValue {
    param($Row, [string]$Col)
    $v = [string]$Row.$Col
    if ($Col -eq '人の処理') { if ($v.StartsWith('済み')) { return '済み' } elseif ($v.StartsWith('分類項目だけ')) { return '分類項目だけ' } elseif ($v) { return $v } else { return '（なし）' } }
    if ($Col -eq '保存' -or $Col -eq '確認') { if ($v) { return $v } else { return '（なし）' } }
    if ($Col -eq '照合') { $v = $v -replace '（件名か受信日時が控えと違う）', '' }
    elseif ($Col -eq '優先度' -and $v) { $v = $v.Substring(0, 1) }
    if (-not $v) { $v = '（なし）' }
    return $v
}

# --- 一覧（HTML）の見た目：判定などの値ごとの色分け ---
#   Kind：do（緑）／chk（黄）／lnk（青）／man（だいだい）／err（赤）／done（灰）／skip（うすい灰）／out（うすい字）／hot（赤い強調）
function Get-ValueKind {
    param([string]$Col, [string]$Value)
    $v = [string]$Value
    if (-not $v) { return '' }
    if ($Col -eq '照合') {
        if ($v -like '一致*') { return 'do' }
        if ($v -like 'ツールだけ*') { return 'chk' }
        if ($v -like '取りこぼし*') { return 'err' }
        if ($v -like 'スキップ*') { return 'skip' }
        return 'out'
    }
    if ($Col -eq '人の処理') { if ($v.StartsWith('済み')) { return 'hdone' } elseif ($v.StartsWith('分類項目だけ')) { return 'hcat' } else { return 'hyet' } }
    if ($Col -eq '確認') {
        if ($v -like '未処理*' -or $v -eq 'コピー失敗' -or $v -eq '確認できない') { return 'err' }
        if ($v -eq 'コピーした') { return 'do' }
        if ($v -eq 'コピーもれ？' -or $v -eq '保存もれ？') { return 'man' }
        if ($v -eq '保存もれ？（リンク）' -or $v -eq '要確認' -or $v -eq 'ツールがコピー済み') { return 'chk' }
        if ($v -like '処理済み*') { return 'do' }
        return 'out'
    }
    if ($Col -eq '保存') {
        if ($v -eq 'あり') { return 'do' }
        if ($v -eq 'あり（別の添付）' -or $v -eq 'ほかのメールの分あり') { return 'chk' }
        if ($v -like 'あり（*') { return 'out' }
        if ($v -eq 'なし' -or $v -eq '一部なし') { return 'err' }
        if ($v -eq 'リンク・見当たらない') { return 'man' }
        if ($v -like '*似た名前あり') { return 'chk' }
        return 'out'
    }
    if ($Col -eq '採点') { if ($v.StartsWith('○')) { return 'do' } else { return 'err' } }
    if ($Col -eq '優先度') { if ($v.StartsWith('高')) { return 'hot' } elseif ($v.StartsWith('中')) { return 'chk' } else { return 'out' } }
    if ($Col -eq '結果') { if ($v -like '完了*') { return 'do' } elseif ($v -like 'エラー*') { return 'err' } else { return '' } }
    if ($Col -eq '判定') {
        if ($v -eq '処理する') { return 'do' }
        if ($v -eq '要確認（リンク）') { return 'lnk' }
        if ($v -like '要確認*') { return 'chk' }
        if ($v -eq '手作業で確認') { return 'man' }
        if ($v -eq 'エラー') { return 'err' }
        if ($v -eq '処理済み') { return 'done' }
        if ($v -eq 'スキップ') { return 'skip' }
        if ($v -eq '対象外') { return 'out' }
        if ($v -eq 'メールを取り除く' -or $v -eq '分類を外す') { return 'chk' }
        if ($v -eq 'ファイルを取り出す') { return 'man' }
        return 'out'
    }
    return ''
}
# 数のボタンを並べる順（見てほしい順）
function Get-ValueRank {
    param([string]$Col, [string]$Value)
    $v = [string]$Value
    $order = @()
    if ($Col -eq '判定') { $order = @('処理する', '要確認', '要確認（リンク）', '手作業で確認', 'エラー', 'メールを取り除く', 'ファイルを取り出す', '分類を外す', 'スキップ', '処理済み', '対象外') }
    elseif ($Col -eq '照合') { $order = @('一致', 'ツールだけ', '取りこぼし', '元のメール', 'スキップ') }
    elseif ($Col -eq '保存') { $order = @('なし', '一部なし', 'リンク・見当たらない', 'ほかのメールの分あり', '似た名前あり', 'リンク・似た名前あり', 'あり（別', 'あり（', 'あり', '添付なし', '調べられない') }
    if ($Col -eq '確認') { $order = @('コピー失敗', '確認できない', 'コピーした', '未処理（請求書）', '未処理（リンク）', 'コピーもれ？', '保存もれ？', '保存もれ？（リンク）', '要確認', 'ツールがコピー済み', '対応不要らしい', '確認済み', '処理済み') }
    for ($i = 0; $i -lt $order.Count; $i++) {
        if ($Col -eq '判定' -or $Col -eq '確認') { if ($v -eq $order[$i]) { return $i } }
        elseif ($v.StartsWith($order[$i])) { return $i }
    }
    return 99
}
# 値の意味（一覧の上の、数のボタンに添える短い説明）
function Get-ValueHint {
    param([string]$Col, [string]$Value)
    $v = [string]$Value
    if ($Col -eq '判定') {
        if ($v -eq '処理する') { return '請求書の添付があると判断したメールです' }
        if ($v -eq '要確認（リンク）') { return 'リンクから請求書を受け取るメールのようです' }
        if ($v -eq '要確認') { return '請求書かどうか、人が見て判断します' }
        if ($v -eq '手作業で確認') { return '中を確認できません（パスワード付きZIPなど）' }
        if ($v -eq 'エラー') { return '確認中にエラーが出ました' }
        if ($v -eq '処理済み') { return 'コピー先に、もうコピーがあるメールです（何もしません）' }
        if ($v -eq 'スキップ') { return '再送・訂正版があるなどで、処理しません' }
        if ($v -eq '対象外') { return '請求書ではなさそうです' }
        return ''
    }
    if ($Col -eq '確認') {
        if ($v -eq 'コピーした') { return '今回、本ツールがコピー先へコピーしたメール。内容を確認のうえ、PDF を保存してください' }
        if ($v -eq 'コピー失敗') { return 'コピー処理に失敗したメール。「理由」の列をご確認ください' }
        if ($v -eq '確認できない') { return '処理中にエラーが発生し、請求書かどうかを判定できなかったメール。開いてご確認ください' }
        if ($v -eq 'ツールがコピー済み') { return '前回までに本ツールがコピーしたメール。担当者の控えには未登録です' }
        if ($v -eq '未処理（請求書）') { return '請求書が添付されていますが、担当者の控えにもコピー先にもコピーがないメール' }
        if ($v -eq '未処理（リンク）') { return 'リンクから取得する請求書で、担当者の控えにコピーがないメール（リンクからの取得は担当者が行います）' }
        if ($v -eq 'コピーもれ？') { return '保存先に PDF はありますが、担当者の控えにメールのコピーがないメール' }
        if ($v -eq '保存もれ？') { return '担当者がコピー済みで、保存先に PDF が見当たらないメール' }
        if ($v -eq '保存もれ？（リンク）') { return '担当者がコピー済みのリンクの請求書で、保存先に該当するファイルがないメール（目安）' }
        if ($v -eq '要確認') { return '請求書の可能性がありますが、判定できなかったメール。担当者は未処理です' }
        if ($v -eq '対応不要らしい') { return '再送の旧版、同一添付のメール、請求書以外の書類など。対応は不要と推定されるメール' }
        if ($v -eq '確認済み') { return '担当者が除外用の分類項目を付けたメール。上の表には表示しません' }
        if ($v -eq '処理済み') { return '担当者がコピー済みで、問題が見当たらないメール' }
        return ''
    }
    if ($Col -eq '保存') {
        if ($v -eq 'あり') { return '請求書の添付と中身が同じファイルが、保存先にあります' }
        if ($v -eq 'なし') { return '請求書の添付と中身が同じファイルが、保存先に見当たりません' }
        if ($v -eq '一部なし') { return '請求書の添付のうち、いくつかが保存先に見当たりません' }
        if ($v -eq 'あり（別の添付）') { return 'ツールが請求書と判断した添付ではなく、同じメールの別の添付が、保存先にあります' }
        if ($v -eq 'ほかのメールの分あり') { return '会社名の入ったファイルはあるが、同じ会社のほかのメールの添付と同じ中身です（再送で差し替えたときなど）' }
        if ($v -like 'あり（*') { return '中身が同じファイルが、差し替え前のファイルを入れるフォルダ（old など）にだけあります' }
        if ($v -eq '似た名前あり') { return '中身が同じファイルはないが、同じ月のフォルダに、会社名の入ったファイルはあります（目安）' }
        if ($v -eq 'リンク・似た名前あり') { return 'リンクの請求書。同じ月のフォルダに、会社名の入ったファイルがあります（目安）' }
        if ($v -eq 'リンク・見当たらない') { return 'リンクの請求書。同じ月のフォルダに、会社名の入ったファイルが見当たりません（目安）' }
        if ($v -like '添付なし*') { return '保存する添付がないメールです' }
        if ($v -eq '調べられない') { return '元のメールが見つからないため、調べられません' }
        return ''
    }
    if ($Col -eq '照合') {
        if ($v -like '一致*') { return '人が処理し、ツールも拾ったメール' }
        if ($v -like 'ツールだけ*') { return 'ツールは拾ったが、人は処理していないメール' }
        if ($v -like '取りこぼし*') { return '人は処理したが、ツールは拾えなかったメール' }
        if ($v -like '元のメール*') { return '控えにはあるが、元のメールが見つからない' }
        if ($v -like 'スキップ*') { return '設定で飛ばしたメール' }
        return ''
    }
    return ''
}

# 色つきのしるし。「高（請求書と判断）」「×（取りこぼし）」のような値は、はじめの言葉をしるしにして、かっこの中は小さく添える
# 画面に出すときの言い方（表示だけ。CSV の値と、絞り込みの働きは変えない）
function Get-ValueLabel {
    param([string]$Col, [string]$Value)
    $v = [string]$Value
    if ($Col -eq '確認') {
        switch ($v) {
            '確認できない'         { return '判定不可' }
            'コピーした'           { return 'コピー済み（今回）' }
            'ツールがコピー済み'   { return 'コピー済み（前回まで）' }
            '未処理（請求書）'     { return '未コピー（請求書）' }
            'コピーもれ？'         { return 'コピー漏れの疑い' }
            '保存もれ？'           { return '保存漏れの疑い' }
            '保存もれ？（リンク）' { return '保存漏れの疑い（リンク）' }
            '対応不要らしい'       { return '対応不要（推定）' }
            '確認済み'             { return '除外設定済み' }
        }
        return $v
    }
    if ($Col -eq '人の処理') {
        if ($v.StartsWith('済み')) { return '処理済み' + $v.Substring(2) }
        if ($v.StartsWith('まだ')) { return '未処理' + $v.Substring(2) }
    }
    return $v
}

function Get-BadgeHtml {
    param([string]$Col, [string]$Value)
    $v = [string]$Value
    $bk = Get-ValueKind $Col $v
    $v = Get-ValueLabel $Col $v
    $main = $v; $sub = ''
    if ($Col -ne '判定') {
        $mm = [regex]::Match($v, '^([^（]+)（(.+)）$')
        if ($mm.Success) { $main = [string]$mm.Groups[1].Value; $sub = [string]$mm.Groups[2].Value }
    }
    $cell = "<span class=""b $bk"">$(ConvertTo-HtmlText $main)</span>"
    if ($sub) { $cell += "<small>$(ConvertTo-HtmlText $sub)</small>" }
    return $cell
}

# ==== 未処理チェックの画面（アプリのような画面） ここから ====
# 文字を、画面の中のデータ（JSON）に入れられる形にする（< > & ' も \u の形にして、画面の作りを壊せないようにする）
function ConvertTo-JsText {
    param($Text)
    $jt = [string]$Text
    $jb = New-Object System.Text.StringBuilder
    [void]$jb.Append([char]34)
    foreach ($jc in $jt.ToCharArray()) {
        $jn = [int]$jc
        if ($jn -eq 34) { [void]$jb.Append('\"') }
        elseif ($jn -eq 92) { [void]$jb.Append('\\') }
        elseif ($jn -lt 32 -or $jn -eq 60 -or $jn -eq 62 -or $jn -eq 38 -or $jn -eq 39 -or $jn -eq 127 -or $jn -eq 0x2028 -or $jn -eq 0x2029 -or ($jn -ge 0xD800 -and $jn -le 0xDFFF)) { [void]$jb.Append('\u' + $jn.ToString('x4')) }
        else { [void]$jb.Append($jc) }
    }
    [void]$jb.Append([char]34)
    return $jb.ToString()
}
# 名前と値の組を、{ "名前":"値", … } の形にする（$Pairs は、名前・値・名前・値…の順）
function ConvertTo-JsObject {
    param([string[]]$Pairs)
    $jp = New-Object System.Collections.Generic.List[string]
    for ($ji = 0; $ji + 1 -lt $Pairs.Count; $ji += 2) { $jp.Add((ConvertTo-JsText $Pairs[$ji]) + ':' + (ConvertTo-JsText $Pairs[$ji + 1])) }
    return '{' + ($jp -join ',') + '}'
}
# 未処理チェックの画面：左に分類、まん中にメールの一覧、右に内容（メールを 1 通ずつ確かめるための画面）
#   番号は、Write-Report と同じ付け方（メールの行に、上から順）。CSV の「番号」と同じになる
function Write-WatchApp {
    param($Rows, [string]$HtmlPath, [string]$TableName = '', [string]$CsvName = '', [string]$Sub = '', [string]$Lead = '', [string]$CopyNote = '', [string[]]$Notes = @(), [string]$Fatal = '', [bool]$TagMode = $false, [string]$Version = '', [string[]]$CopyLines = @(), [string]$CopyPlace = '')
    $copyGap = '保存先に PDF はありますが、担当者の控えフォルダにこのメールのコピーが見当たりません。控えへのコピー漏れがないかご確認ください。'
    if ($TagMode) { $copyGap = '処理済みの分類項目、または保存先の PDF はありますが、担当者の控えフォルダにこのメールのコピーが見当たりません。控えへのコピー漏れがないかご確認ください。' }
    $defs = @(
        @('コピー失敗', 'コピー失敗', 'todo', 'エラー', 'red', 'コピー処理に失敗しました。メールを開き、通常の手順で手動コピーしてください。失敗の理由は、下の「判定理由」に記載しています。'),
        @('確認できない', '判定不可', 'todo', 'エラー', 'red', '本ツールでは、このメールの内容を判定できませんでした。メールを開き、請求書に該当するかをご確認ください。'),
        @('コピーした', 'コピー済み', 'todo', '請求書（添付）', 'green', 'コピー先へのコピーが完了しています。メールを開いて内容を確認し、請求書の PDF を保存してください。'),
        @('ツールがコピー済み', 'コピー済み', 'todo', '請求書（添付）', 'green', 'コピー先へのコピーが完了しています。メールを開いて内容を確認し、請求書の PDF を保存してください。'),
        @('未処理（請求書）', '未コピー', 'todo', '請求書（添付）', 'red', '請求書と判定しましたが、担当者の控えにもコピー先にも存在しません。メールを開いて確認し、通常の手順で処理してください。'),
        @('未処理（リンク）', '未処理', 'todo', '請求書（リンク）', 'amber', 'リンクから請求書を取得するメールです。メールを開いてリンクから請求書を取得し、通常の手順で処理してください。'),
        @('要確認', '要確認', 'maybe', '要確認', 'yellow', '請求書の可能性がありますが、本ツールでは判定できませんでした。担当者は未処理です。メールを開き、請求書に該当するかをご確認ください。'),
        @('コピーもれ？', 'コピー漏れの疑い', 'maybe', '処理漏れの疑い', 'amber', $copyGap),
        @('保存もれ？', '保存漏れの疑い', 'maybe', '処理漏れの疑い', 'amber', '担当者によるコピーは完了していますが、請求書の PDF が保存先の該当月フォルダに見当たりません。保存漏れがないかご確認ください。再印刷や一括保存を行った場合は、保存済みでも表示されることがあります。'),
        @('保存もれ？（リンク）', '保存漏れの疑い（リンク）', 'maybe', '処理漏れの疑い', 'yellow', '担当者がコピー済みの、リンクの請求書です。保存先に該当するファイルが見当たりません（目安）。保存漏れがないかご確認ください。'),
        @('処理済み', '処理済み', 'ok', '', 'ok', '担当者によるコピーが完了しており、問題は見当たりません。対応は不要です。'),
        @('対応不要らしい', '対応不要（推定）', 'ok', '', 'gray', '再送の旧版、同一添付のメール、請求書以外の書類などです。対応は不要と推定されます。'),
        @('確認済み', '除外設定済み', 'ok', '', 'gray', '担当者が Outlook で除外用の分類項目を付けたメールです。対応は不要です。')
    )
    $stJson = New-Object System.Collections.Generic.List[string]
    foreach ($d in $defs) { $stJson.Add((ConvertTo-JsObject @('name', $d[0], 'label', $d[1], 'group', $d[2], 'sub', $d[3], 'kind', $d[4], 'todo', $d[5]))) }
    # 番号（Write-Report と同じ付け方）
    $noMap = @{}
    $no = 0
    foreach ($r in $Rows) {
        $eid = [string]$r.EntryID
        if (-not $eid -or $noMap.ContainsKey($eid)) { continue }
        $no++
        $noMap[$eid] = $no
    }
    $rowJson = New-Object System.Collections.Generic.List[string]
    foreach ($r in $Rows) {
        $eid = [string]$r.EntryID
        $rno = ''
        if ($eid -and $noMap.ContainsKey($eid)) { $rno = [string]$noMap[$eid] }
        $key = [string]$r.MessageId
        if (-not $key) { $key = $eid }
        $rowJson.Add((ConvertTo-JsObject @(
            'no', $rno, 'st', [string]$r.確認, 'dt', [string]$r.受信日時, 'from', [string]$r.差出人, 'subj', [string]$r.件名,
            'att', [string]$r.添付ファイル, 'why', [string]$r.理由, 'cp', [string]$r.コピー先, 'sf', [string]$r.保存先のファイル,
            'fo', [string]$r.フォルダ, 'cat', [string]$r.分類項目, 'hum', [string]$r.人の処理, 'mt', [string]$r.見立て,
            'href', [string](Get-MailHref $r), 'key', $key)))
    }
    $noteJson = New-Object System.Collections.Generic.List[string]
    foreach ($nt in @($Notes)) { if ($nt) { $noteJson.Add((ConvertTo-JsText $nt)) } }
    $lineJson = New-Object System.Collections.Generic.List[string]
    foreach ($nt in @($CopyLines)) { if ($nt) { $lineJson.Add((ConvertTo-JsText $nt)) } }
    $metaJson = '{' + (ConvertTo-JsText 'sub') + ':' + (ConvertTo-JsText $Sub) + ',' + (ConvertTo-JsText 'lead') + ':' + (ConvertTo-JsText $Lead) + ',' +
        (ConvertTo-JsText 'copy') + ':' + (ConvertTo-JsText $CopyNote) + ',' + (ConvertTo-JsText 'fatal') + ':' + (ConvertTo-JsText $Fatal) + ',' +
        (ConvertTo-JsText 'table') + ':' + (ConvertTo-JsText $TableName) + ',' + (ConvertTo-JsText 'csv') + ':' + (ConvertTo-JsText $CsvName) + ',' +
        (ConvertTo-JsText 'made') + ':' + (ConvertTo-JsText ((Get-Date).ToString('yyyy/MM/dd HH:mm'))) + ',' + (ConvertTo-JsText 'version') + ':' + (ConvertTo-JsText $Version) + ',' +
        (ConvertTo-JsText 'place') + ':' + (ConvertTo-JsText $CopyPlace) + ',' + (ConvertTo-JsText 'lines') + ':[' + ($lineJson -join ',') + '],' +
        (ConvertTo-JsText 'notes') + ':[' + ($noteJson -join ',') + ']}'
    $data = '{"meta":' + $metaJson + ',"states":[' + ($stJson -join ',') + '],"rows":[' + ($rowJson -join ',') + ']}'
    $page = @'
<!DOCTYPE html>
<html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>請求メール 未処理チェック</title>
<style>
*{box-sizing:border-box}
html,body{height:100%;margin:0}
body{font-family:"Yu Gothic UI","Meiryo UI",Meiryo,"Hiragino Sans","Segoe UI",sans-serif;font-size:14px;line-height:1.55;color:#1f2733;background:#eef1f5;display:flex;flex-direction:column;overflow:hidden}
button,input,select{font:inherit;color:inherit}
button{cursor:pointer}
:focus-visible{outline:2px solid #2f6fde;outline-offset:1px}
/* ---- 上の帯 ---- */
.top{flex:0 0 auto;display:flex;align-items:center;gap:18px;padding:9px 16px;background:#1d2b44;color:#fff}
.brand{display:flex;align-items:center;gap:10px;min-width:0}
.logo{flex:0 0 auto;width:34px;height:34px;border-radius:8px;background:#fff;color:#1d2b44;font-weight:700;font-size:18px;display:flex;align-items:center;justify-content:center}
.t1{font-size:16px;font-weight:700;white-space:nowrap}
.t2{font-size:12px;color:#c3cde0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.prog{flex:0 1 300px;min-width:170px;margin-left:auto}
.progt{font-size:12px;color:#dfe6f3;display:flex;justify-content:space-between;gap:8px;white-space:nowrap}
.progt b{font-size:14px;color:#fff}
.bar{height:7px;margin-top:3px;border-radius:4px;background:#3a4a68;overflow:hidden}
.bar i{display:block;height:100%;width:0;background:#4cc38a;border-radius:4px;transition:width .2s}
.search{flex:0 1 320px;position:relative;min-width:180px}
.search input{width:100%;padding:7px 30px 7px 11px;border:1px solid #3a4a68;border-radius:7px;background:#fff;color:#1f2733}
.search button{position:absolute;right:4px;top:50%;transform:translateY(-50%);width:24px;height:24px;border:0;border-radius:12px;background:transparent;color:#5d6473;font-size:16px;line-height:1;display:none}
.search.has button{display:block}
.alert{flex:0 0 auto;padding:9px 16px;background:#b3261e;color:#fff;font-weight:700}
/* ---- 3 つの欄 ---- */
.body{flex:1 1 auto;display:flex;min-height:0}
.side{flex:0 0 232px;overflow-y:auto;padding:10px 8px 16px;background:#f7f8fa;border-right:1px solid #d9dee6}
.nav{display:flex;align-items:center;gap:8px;width:100%;padding:6px 9px;margin:1px 0;border:0;border-radius:7px;background:transparent;text-align:left}
.nav:hover{background:#e6eaf1}
.nav.on{background:#1d2b44;color:#fff}
.nav .lb{flex:1 1 auto;min-width:0}
.nav .ct{flex:0 0 auto;min-width:26px;padding:0 7px;border-radius:10px;background:#e1e5ec;color:#3b4454;font-size:12px;font-weight:700;text-align:center}
.nav.on .ct{background:#fff;color:#1d2b44}
.nav.grp{margin-top:10px;font-weight:700}
.nav.sub{padding-left:28px;font-size:13px}
.nav.zero{color:#8a93a3}
.dot{flex:0 0 auto;width:10px;height:10px;border-radius:5px;background:#9aa3b2}
.g-todo .dot{background:#d93025}.g-maybe .dot{background:#e0a200}.g-ok .dot{background:#2e9e5b}
.g-todo .grp .ct.left{background:#d93025;color:#fff}
.g-maybe .grp .ct.left{background:#f3d27a;color:#5c4300}
.nav.sub .ct{background:transparent;color:#5d6473;font-weight:400;padding:0 4px}
.nav.sub .ct.left{color:#1f2733;font-weight:700}
.nav.on .ct,.nav.on .ct.left,.g-todo .nav.grp.on .ct.left,.g-maybe .nav.grp.on .ct.left{background:#fff;color:#1d2b44}
.nav.home{margin-bottom:2px;font-weight:700;border:1px solid transparent}
.nav.home.cur{border-color:#b9c4d8;background:#fff}
.nav.home.cur:after{content:"表示中";font-size:11px;font-weight:400;color:#5d6473}
.sidefoot{margin:14px 9px 0;padding-top:10px;border-top:1px solid #d9dee6;font-size:12px;color:#5d6473}
.sidefoot a{color:#1a4fb0}
/* ---- まん中：一覧 ---- */
.list{flex:0 0 clamp(340px,33vw,470px);display:flex;flex-direction:column;min-width:0;background:#fff;border-right:1px solid #d9dee6}
.lhead{flex:0 0 auto;padding:10px 12px 8px;border-bottom:1px solid #e3e7ee}
.lhead h2{margin:0;font-size:16px;display:flex;align-items:baseline;gap:8px}
.lhead h2 small{font-size:12px;font-weight:400;color:#5d6473}
.lhint{margin:3px 0 0;font-size:12px;color:#5d6473}
.ltools{display:flex;align-items:center;gap:10px;margin-top:7px;font-size:12px;color:#3b4454;flex-wrap:wrap}
.ltools select{padding:3px 6px;border:1px solid #cfd5de;border-radius:6px;background:#fff}
.ltools label{display:inline-flex;align-items:center;gap:4px;cursor:pointer}
.hid{margin:6px 0 0;font-size:12px;color:#3b4454}
.hid button{border:0;background:none;padding:0;margin-left:6px;color:#1a4fb0;text-decoration:underline}
.bulk{margin:7px 0 0;font-size:12px;color:#3b4454;display:flex;align-items:center;gap:6px;flex-wrap:wrap}
.bulk button{padding:3px 10px;border:1px solid #cfd5de;border-radius:6px;background:#fff;font-size:12px;color:#1c2330}
.bulk button:hover{background:#eef3fb}
.bulk button.go{background:#1f7a3d;border-color:#1f7a3d;color:#fff;font-weight:700}
.bulk button.go:hover{background:#19652f}
.bulk.ask{padding:6px 8px;border:1px solid #e3c46a;border-radius:6px;background:#fff8e1}
.bulk .undo{border:0;background:none;padding:0;color:#1a4fb0;text-decoration:underline}
.pbtn{margin-left:auto;padding:2px 8px;border:1px solid #cfd5de;border-radius:6px;background:#fff;font-size:12px;font-weight:400;color:#3b4454;white-space:nowrap}
.pbtn:hover{background:#eef3fb}
.sidetop{display:flex;margin:0 2px 6px}
.strip{display:none;flex:0 0 34px;width:34px;border:0;border-right:1px solid #d9dee6;background:#e9edf3;color:#1a4fb0;font-size:13px;font-weight:700;padding:12px 0;align-items:flex-start;justify-content:center;cursor:pointer}
.strip span{display:block;width:1em;word-break:break-all;overflow-wrap:anywhere;white-space:normal;line-height:1.35}
.homebtn{display:none}
body.noside .homebtn{display:inline-block}
.strip:hover{background:#dbe5f5}
body.noside .side{display:none}
body.noside #sideOpen{display:flex}
@media (min-width:1100px){body.nolist .list{display:none}body.nolist #listOpen{display:flex}body.home.noov .ov{display:none}body.home.noov #ovOpen{display:flex}}
@media (max-width:1099px){#listHide,#ovHide{display:none}}
.card.res summary{cursor:pointer;font-weight:700;font-size:15px}
.card.res[open] summary{margin-bottom:6px}
.other{margin:6px 0 0;font-size:12px}
.other button{border:0;background:none;padding:0;color:#1a4fb0;text-decoration:underline}
.items{flex:1 1 auto;overflow-y:auto;outline:none}
.it{display:flex;gap:8px;padding:9px 10px 9px 6px;border-bottom:1px solid #edf0f4;border-left:4px solid transparent;cursor:pointer}
.it:hover{background:#f5f7fa}
.it.sel{background:#e8f0ff;border-left-color:#2f6fde}
.it.done .itb{opacity:.55}
.ck{flex:0 0 auto;width:24px;height:24px;margin-top:1px;border:2px solid #b5bdca;border-radius:12px;background:#fff;color:transparent;font-size:13px;font-weight:700;line-height:1;padding:0}
.ck:hover{border-color:#2e9e5b;color:#9fd3b6}
.ck.on{background:#2e9e5b;border-color:#2e9e5b;color:#fff}
.itb{flex:1 1 auto;min-width:0}
.r1{display:flex;align-items:center;gap:7px}
.r1 .from{flex:1 1 auto;min-width:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:#3b4454;font-size:13px}
.r1 .dt{flex:0 0 auto;font-size:12px;color:#5d6473;white-space:nowrap}
.r2{margin-top:2px;font-weight:700;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.r3{font-size:12px;color:#5d6473;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.empty{padding:40px 20px;text-align:center;color:#5d6473}
.empty b{display:block;margin-bottom:6px;font-size:15px;color:#1f2733}
.empty .big{display:block;width:46px;height:46px;margin:0 auto 10px;border-radius:23px;background:#dff3e7;color:#1c7a45;font-size:24px;line-height:46px}
/* ---- しるし（バッジ） ---- */
.b{display:inline-block;flex:0 0 auto;padding:0 8px;border-radius:10px;font-size:12px;font-weight:700;white-space:nowrap;background:#eceff3;color:#3b4454}
.k-red{background:#fddcda;color:#a61b14}
.k-green{background:#d9f0e2;color:#17693b}
.k-amber{background:#fde3c8;color:#8a4500}
.k-yellow{background:#fbefc0;color:#6b4e00}
.k-blue{background:#dbe8ff;color:#1a4fb0}
.k-gray{background:#eceff3;color:#4a5363}
.k-ok{background:#e3f3ea;color:#2a6b47}
/* ---- 右：内容 ---- */
.detail{flex:1 1 auto;min-width:0;overflow-y:auto;padding:14px 20px 28px;background:#fbfcfd}
.dbar{display:flex;align-items:center;gap:8px;margin-bottom:10px;font-size:12px;color:#5d6473}
.dbar .sp{flex:1 1 auto}
.sbtn{padding:4px 11px;border:1px solid #cfd5de;border-radius:6px;background:#fff;font-size:13px}
.sbtn:hover{background:#eef1f5}
.sbtn[disabled]{opacity:.4;cursor:default}
.back{display:none}
.dtitle{margin:8px 0 4px;font-size:19px;line-height:1.4;word-break:break-word}
.dmeta{color:#3b4454;word-break:break-word}
.dmeta span+span:before{content:"　・　";color:#b5bdca}
.todo{margin:14px 0 12px;padding:11px 14px;border-radius:8px;border-left:5px solid #9aa3b2;background:#f0f2f5}
.todo h3{margin:0 0 2px;font-size:13px}
.todo p{margin:0;font-size:15px}
.todo.k-red{background:#fff1f0;border-left-color:#d93025;color:#1f2733}.todo.k-red h3{color:#a61b14}
.todo.k-green{background:#eef9f2;border-left-color:#2e9e5b;color:#1f2733}.todo.k-green h3{color:#17693b}
.todo.k-amber{background:#fff5e9;border-left-color:#e07b00;color:#1f2733}.todo.k-amber h3{color:#8a4500}
.todo.k-yellow{background:#fffae6;border-left-color:#e0a200;color:#1f2733}.todo.k-yellow h3{color:#6b4e00}
.todo.k-blue{background:#f0f5ff;border-left-color:#2f6fde;color:#1f2733}.todo.k-blue h3{color:#1a4fb0}
.todo.k-ok,.todo.k-gray{background:#f1f6f3;border-left-color:#7fb596;color:#1f2733}.todo.k-ok h3,.todo.k-gray h3{color:#2a6b47}
.acts{display:flex;gap:10px;flex-wrap:wrap;align-items:center}
.btn{display:inline-flex;align-items:center;gap:6px;padding:9px 18px;border:1px solid #cfd5de;border-radius:8px;background:#fff;font-weight:700;text-decoration:none;color:#1f2733}
.btn:hover{background:#eef1f5}
.btn.pri{background:#2f6fde;border-color:#2f6fde;color:#fff}
.btn.pri:hover{background:#255fc4}
.btn.okon{background:#2e9e5b;border-color:#2e9e5b;color:#fff}
.btn.ok{border-color:#2e9e5b;color:#17693b}
.btn.ok:hover{background:#eef9f2}
.steps{display:flex;flex-direction:column;gap:10px;margin:4px 0 10px}
.step{display:flex;align-items:center;gap:14px;padding:13px 16px;border:1px solid #dfe3e9;border-radius:10px;background:#fff}
.step.now{border-color:#2f6fde;box-shadow:0 0 0 2px #dbe8ff}
.step.fin{background:#f4f8f5;color:#5d6473}
.step .num{flex:0 0 auto;width:36px;height:36px;border-radius:18px;background:#e1e5ec;color:#1f2733;font-size:17px;font-weight:700;display:flex;align-items:center;justify-content:center}
.step.now .num{background:#2f6fde;color:#fff}
.step.fin .num{background:#2e9e5b;color:#fff}
.step .smid{flex:1 1 auto;min-width:0}
.step .st1 b{font-size:16px;margin-right:10px}
.step .st1 .cnt{font-weight:700;color:#a61b14}
.step.fin .st1 .cnt{color:#17693b;font-weight:400}
.step .st2{font-size:13px;color:#3b4454}
.step .btn{flex:0 0 auto;white-space:nowrap}
.steps .later{margin:6px 2px 0;font-size:13px;font-weight:700;color:#8a5a00}
.okline{margin:0 0 4px;color:#3b4454}
.lnk{border:0;background:none;padding:0;color:#1a4fb0;text-decoration:underline}
.allok{padding:26px 16px;border:1px solid #cfe6d8;border-radius:10px;background:#f1f9f4;text-align:center;margin-bottom:10px}
.allok .big{display:block;width:46px;height:46px;margin:0 auto 8px;border-radius:23px;background:#2e9e5b;color:#fff;font-size:24px;line-height:46px}
.tip{margin:7px 0 0;font-size:12px;color:#5d6473}
.fields{margin:16px 0 0;border:1px solid #e3e7ee;border-radius:8px;background:#fff}
.f{display:flex;gap:12px;padding:9px 14px;border-top:1px solid #edf0f4}
.f:first-child{border-top:0}
.f .k{flex:0 0 9.5em;color:#5d6473;font-size:13px}
.f .v{flex:1 1 auto;min-width:0;word-break:break-word;white-space:pre-wrap}
.f .v ul{margin:0;padding-left:1.2em}
/* ---- まとめ ---- */
.ov h2{margin:4px 0 2px;font-size:19px}
.ov .lead{margin:0 0 12px;color:#3b4454}
.tiles{display:flex;gap:12px;flex-wrap:wrap}
.tile{flex:1 1 150px;min-width:150px;padding:12px 14px;border:1px solid #dfe3e9;border-top:5px solid #9aa3b2;border-radius:9px;background:#fff;text-align:left}
.tile:hover{background:#f5f7fa}
.tile .n{display:block;font-size:30px;font-weight:700;line-height:1.15}
.tile .n small{font-size:13px;font-weight:400}
.tile .l{display:block;font-weight:700}
.tile .d{display:block;font-size:12px;color:#5d6473}
.tile.g-todo{border-top-color:#d93025}.tile.g-maybe{border-top-color:#e0a200}.tile.g-ok{border-top-color:#2e9e5b}
.card{margin-top:14px;padding:12px 16px;border:1px solid #e3e7ee;border-radius:9px;background:#fff}
.card h3{margin:0 0 6px;font-size:14px}
.card ul,.card ol{margin:0;padding-left:1.3em}
.card li{margin:3px 0}
.card.res{border-left:5px solid #2f6fde}
.card .big{font-size:15px;font-weight:700;margin:0 0 2px}
.card .sent{margin:0 0 2px}
.card .sep{margin:8px 0;border:0;border-top:1px solid #edf0f4}
.card .cplist{list-style:none;margin:0;padding:0;font-size:15px}
.card .cplist li{margin:0;padding:5px 0;border-top:1px solid #edf0f4}
.card .cplist li:first-child{border-top:0}
.card.more summary{cursor:pointer;font-weight:700;color:#1a4fb0}
.card.more h3{margin:12px 0 4px}
.card a{color:#1a4fb0}
.ver{margin-top:12px;font-size:12px;color:#8a93a3}
kbd{display:inline-block;padding:0 5px;border:1px solid #cfd5de;border-bottom-width:2px;border-radius:4px;background:#fff;font-family:inherit;font-size:12px}
noscript p{margin:0;padding:14px 16px;background:#fff9e8}
/* ---- せまい画面：内容は、一覧の上に重ねて出す ---- */
@media (max-width:1099px){
  .side{flex-basis:200px}
  .list{flex:1 1 auto}
  .detail{display:none}
  body.showd .list{display:none}
  body.showd .detail{display:block}
  .back{display:inline-block}
  .prog{display:none}
}
@media print{body{overflow:visible;display:block}.side,.top .search{display:none}.items,.detail{overflow:visible}}
</style></head><body>
<header class="top">
  <div class="brand"><div class="logo">請</div><div style="min-width:0"><div class="t1">請求メール 未処理チェック</div><div class="t2" id="sub"></div></div></div>
  <div class="prog"><div class="progt"><span>要対応</span><span id="progn"></span></div><div class="bar"><i id="bar"></i></div></div>
  <div class="search" id="sbox"><input id="q" type="text" autocomplete="off" placeholder="検索（差出人・件名・ファイル名など）" aria-label="検索"><button id="qx" type="button" title="検索条件をクリア" aria-label="検索条件をクリア">×</button></div>
</header>
<div class="alert" id="alert" hidden></div>
<noscript><p>この画面を表示できません（ブラウザーの設定でスクリプトが無効になっています）。同じフォルダにある、ファイル名の末尾が「_表.html」の一覧表、または CSV をご利用ください。</p></noscript>
<div class="body">
  <button class="strip" id="sideOpen" type="button" title="分類パネルを表示"><span>＋分類を表示</span></button>
  <nav class="side" id="side" aria-label="分類"></nav>
  <button class="strip" id="listOpen" type="button" title="一覧パネルを表示"><span>＋一覧を表示</span></button>
  <section class="list" aria-label="メールの一覧">
    <div class="lhead">
      <h2><span id="ltitle"></span><small id="lcount"></small><button class="pbtn" id="listHide" type="button" title="一覧パネルを閉じて、詳細を広く表示">◀ 閉じる</button></h2>
      <p class="lhint" id="lhint"></p>
      <div class="ltools">
        <label>並び替え <select id="sort"><option value="rank">優先度順</option><option value="new">受信日時（新しい順）</option><option value="old">受信日時（古い順）</option><option value="from">差出人順</option></select></label>
        <label><input type="checkbox" id="hide" checked> 確認済みを非表示</label>
      </div>
      <div class="bulk" id="bulk" hidden></div>
      <p class="hid" id="hidnote" hidden></p>
      <p class="other" id="other" hidden></p>
    </div>
    <div class="items" id="items" tabindex="0"></div>
  </section>
  <button class="strip" id="ovOpen" type="button" title="対応状況を表示"><span>＋対応状況を表示</span></button>
  <section class="detail" id="detail" aria-label="メールの内容"></section>
</div>
<script type="application/json" id="data">/*DATA*/</script>
<script>
(function () {
  'use strict';
  var D = JSON.parse(document.getElementById('data').textContent);
  var meta = D.meta || {}, states = D.states || [], rows = D.rows || [];
  var GROUPS = [
    { id: 'todo', label: '要対応', hint: '担当者による対応が必要なメールです。上から順にご確認ください。' },
    { id: 'maybe', label: '確認推奨', hint: '請求書の可能性があるメール（要確認）と、処理漏れの疑いがあるメールです。優先度は低めです。' },
    { id: 'ok', label: '対応不要', hint: '対応の必要がないメールです。' }
  ];
  var SUBHINT = {
    '請求書（添付）': '請求書が添付されているメールです。内容を確認のうえ、PDF を保存してください。',
    '請求書（リンク）': 'リンクから請求書を取得するメールです。',
    'エラー': 'コピーに失敗したメール、および本ツールで内容を判定できなかったメールです。',
    '要確認': '請求書の可能性がありますが、本ツールでは判定できなかったメールです。',
    '処理漏れの疑い': 'コピーまたは保存が漏れている可能性があるメールです。'
  };
  // はじめの画面に出す「やること」の行（上から順に進める）
  var STEP = {
    'エラー': 'コピー失敗・判定不可のメールです。メールを開き、手動で処理してください。',
    '請求書（添付）': 'メールを開いて内容を確認し、請求書の PDF を保存してください。',
    '請求書（リンク）': 'メールを開き、リンクから請求書を取得して保存してください。',
    '要確認': '請求書に該当するかを確認し、該当する場合は通常の手順で処理してください。',
    '処理漏れの疑い': 'コピー・保存の漏れがないかを確認してください。'
  };
  var stBy = {};
  states.forEach(function (s, i) { s.i = i; stBy[s.name] = s; });
  function norm(t) { t = String(t == null ? '' : t); try { t = t.normalize('NFKC'); } catch (e) { } return t.toLowerCase(); }
  rows.forEach(function (r, i) {
    r.i = i;
    if (!stBy[r.st]) { var ns = { name: r.st, label: r.st || '（未分類）', group: 'maybe', kind: 'gray', todo: '', i: states.length }; states.push(ns); stBy[r.st] = ns; }
    r.s = stBy[r.st];
    r.key = r.key || ('x|' + r.dt + '|' + r.from + '|' + r.subj);   // 識別番号のないメールは、日時・差出人・件名で見分ける
    r.text = norm([r.from, r.subj, r.att, r.why, r.sf, r.cp, r.fo, r.cat, r.st, r.s.label, r.mt].join('\n'));
  });

  // ---- 「確認した」の印（この画面だけのメモ。ブラウザーに覚えさせる）
  var LS = 'seikyuWatchDone.v1', done = Object.create(null), lsOk = true;
  // 保存してある印を読む（「constructor」のような名前の識別番号でも困らない入れ物にする）
  function readDone() {
    var m = Object.create(null), o = JSON.parse(window.localStorage.getItem(LS) || '{}');
    if (o && typeof o === 'object' && !Array.isArray(o)) { Object.keys(o).forEach(function (k) { if (typeof o[k] === 'number') { m[k] = o[k]; } }); }
    return m;
  }
  try {
    done = readDone();
    var limit = Date.now() - 200 * 86400000, changed = false;
    Object.keys(done).forEach(function (k) { if (!(done[k] > limit)) { delete done[k]; changed = true; } });
    if (changed) { window.localStorage.setItem(LS, JSON.stringify(done)); }
  } catch (e) { done = Object.create(null); lsOk = false; }
  function isDone(r) { return !!done[r.key]; }
  // 付ける・外す。ほかの窓（前の日の画面など）が付けた印を消さないように、
  // 保存してある内容を読み直してから、今回変えた分だけを書く
  function applyDone(list, on) {
    var now = Date.now(), m = done;
    if (lsOk) { try { m = readDone(); } catch (e) { m = done; } }   // 保存できないときは、この画面の中の印をそのまま使う
    list.forEach(function (r) { if (on) { m[r.key] = now; } else { delete m[r.key]; } });
    done = m;
    try { window.localStorage.setItem(LS, JSON.stringify(done)); } catch (e2) { lsOk = false; }
  }
  function setDone(r, on) { applyDone([r], on); }
  function setDoneMany(list, on) { applyDone(list, on); }

  // ---- 画面の設定（パネルを出す・かくす、確認したメールをかくす）。ブラウザーに覚えさせる
  var UI = 'seikyuWatchUi.v1', ui = {};
  try { ui = JSON.parse(window.localStorage.getItem(UI) || '{}') || {}; } catch (e) { ui = {}; }
  if (typeof ui !== 'object') { ui = {}; }
  function saveUi() { try { window.localStorage.setItem(UI, JSON.stringify(ui)); } catch (e) { } }
  function setPanel(cls, off) { ui[cls] = !!off; if (off) { document.body.classList.add(cls); } else { document.body.classList.remove(cls); } saveUi(); }
  var prefHide = (ui.hide !== false);   // 確認したメールは、はじめはかくす
  var view = 'g:todo', query = '', sortBy = 'rank', hideDone = prefHide, sel = -1, shown = [];
  var home = true;   // ホームにいるあいだだけ、右に「対応状況」を出す。分類を開いているあいだは、えらんだメールだけ（えらんでいなければ、何も出さない）
  var bulkAsk = null, bulkLast = null;   // 一括の確認待ち（どの一覧の何件か）／直前の一括（元に戻す用）
  function $(id) { return document.getElementById(id); }
  function el(tag, cls, text) { var e = document.createElement(tag); if (cls) { e.className = cls; } if (text != null) { e.textContent = text; } return e; }
  function inView(r, v) {
    if (v === 'all') { return true; }
    if (v.slice(0, 2) === 'g:') { return r.s.group === v.slice(2); }
    if (v.slice(0, 2) === 'u:') { return (r.s.group + '|' + (r.s.sub || '')) === v.slice(2); }
    return r.st === v.slice(2);
  }
  function viewInfo(v) {
    if (v === 'all') { return { title: 'すべてのメール', hint: '調査対象のうち、一覧に掲載している全メールです。' }; }
    if (v.slice(0, 2) === 'g:') { for (var i = 0; i < GROUPS.length; i++) { if (GROUPS[i].id === v.slice(2)) { return { title: GROUPS[i].label, hint: GROUPS[i].hint }; } } }
    if (v.slice(0, 2) === 'u:') { var sb = v.slice(2).split('|')[1]; return { title: sb, hint: SUBHINT[sb] || '' }; }
    var s = stBy[v.slice(2)]; return { title: s ? s.label : v.slice(2), hint: s ? s.todo : '' };
  }
  function count(v, onlyLeft) { var n = 0; for (var i = 0; i < rows.length; i++) { if (inView(rows[i], v) && !(onlyLeft && isDone(rows[i]))) { n++; } } return n; }

  // ---- 左：分類
  function navButton(v, label, cls, group) {
    var total = count(v, false), left = count(v, true);
    var b = el('button', 'nav ' + cls + (v === view ? ' on' : '') + (total === 0 ? ' zero' : ''));
    b.type = 'button';
    if (cls.indexOf('grp') >= 0) { b.appendChild(el('span', 'dot')); }
    b.appendChild(el('span', 'lb', label));
    var ct = el('span', 'ct');
    if (group === 'ok' || v === 'all') { ct.textContent = String(total); }
    else if (total > 0 && left === 0) { ct.textContent = '✔'; ct.title = total + ' 件すべて確認済み'; }
    else { ct.textContent = String(left); if (left > 0) { ct.className += ' left'; } if (left !== total) { ct.title = total + ' 件中、未確認 ' + left + ' 件'; } }
    b.appendChild(ct);
    b.onclick = function () { setView(v); };
    return b;
  }
  function renderSide() {
    var side = $('side'); side.textContent = '';
    var stp = el('div', 'sidetop'), shb = el('button', 'pbtn', '◀ 分類を閉じる'); shb.type = 'button'; shb.id = 'sideHide'; shb.title = '分類パネルを閉じて、広く表示';
    shb.onclick = function () { setPanel('noside', true); }; stp.appendChild(shb); side.appendChild(stp);
    var hb = el('button', 'nav home' + (home ? ' cur' : ''), null);
    hb.type = 'button'; hb.id = 'navHome'; hb.appendChild(el('span', 'lb', 'ホーム')); hb.onclick = goHome;
    side.appendChild(hb);
    GROUPS.forEach(function (g) {
      var box = el('div', 'g-' + g.id);
      box.appendChild(navButton('g:' + g.id, g.label, 'grp', g.id));
      var seen = {};
      states.forEach(function (s) {
        if (s.group !== g.id || !s.sub || seen[s.sub]) { return; }
        seen[s.sub] = true;
        var v = 'u:' + g.id + '|' + s.sub;
        if (count(v, false) === 0) { return; }
        box.appendChild(navButton(v, s.sub, 'sub', g.id));
      });
      side.appendChild(box);
    });
    var all = navButton('all', 'すべてのメール', 'grp', 'all'); side.appendChild(all);
    var foot = el('div', 'sidefoot');
    foot.appendChild(el('div', null, '数字は未確認の件数です。'));
    if (meta.table) { var a = el('a', null, '一覧表で表示（旧画面）'); a.href = encodeURIComponent(meta.table); a.target = '_blank'; a.rel = 'noopener'; var d = el('div'); d.style.marginTop = '6px'; d.appendChild(a); foot.appendChild(d); }
    side.appendChild(foot);
  }

  // ---- 上：やることの残り
  function renderProg() {
    var total = count('g:todo', false), left = count('g:todo', true);
    $('progn').textContent = '';
    if (total === 0) { $('progn').appendChild(el('b', null, '該当なし')); $('bar').style.width = '100%'; return; }
    $('progn').appendChild(el('span', null, '残り '));
    $('progn').appendChild(el('b', null, String(left)));
    $('progn').appendChild(el('span', null, ' 件 ／ ' + total + ' 件'));
    $('bar').style.width = Math.round((total - left) * 100 / total) + '%';
  }

  // ---- まん中：一覧
  function compute() {
    var q = norm(query).trim(), out = [], i, r;
    for (i = 0; i < rows.length; i++) {
      r = rows[i];
      if (!inView(r, view)) { continue; }
      if (q && r.text.indexOf(q) < 0) { continue; }
      if (hideDone && isDone(r) && r.i !== sel) { continue; }
      out.push(r);
    }
    if (sortBy === 'new') { out.sort(function (a, b) { return a.dt < b.dt ? 1 : a.dt > b.dt ? -1 : a.i - b.i; }); }
    else if (sortBy === 'old') { out.sort(function (a, b) { return a.dt > b.dt ? 1 : a.dt < b.dt ? -1 : a.i - b.i; }); }
    else if (sortBy === 'rank') { out.sort(function (a, b) { return (a.s.i - b.s.i) || (a.i - b.i); }); }
    else if (sortBy === 'from') { out.sort(function (a, b) { var c = String(a.from).localeCompare(String(b.from), 'ja'); return c !== 0 ? c : (a.dt < b.dt ? 1 : a.dt > b.dt ? -1 : a.i - b.i); }); }
    return out;
  }
  // ---- 一括で確認済みにする／解除する（今の一覧に表示中のメールだけ）
  function bulkTargets(on) { return shown.filter(function (r) { return on ? !isDone(r) : isDone(r); }); }
  function bulkKey(on, q, n) { return (on ? '1' : '0') + '\n' + view + '\n' + q + '\n' + n; }
  function renderBulk(q) {
    var box = $('bulk'), info = viewInfo(view), yet = bulkTargets(true), fin = bulkTargets(false);
    box.textContent = ''; box.hidden = true; box.className = 'bulk';
    var on = yet.length > 0, list = on ? yet : (hideDone ? [] : fin), n = list.length;   // 解除は、確認済みを表示しているときだけ
    if (bulkAsk && n > 0 && bulkAsk === bulkKey(on, q, n)) {
      box.className = 'bulk ask';
      box.appendChild(el('span', null, '「' + info.title + '」' + (q ? 'の検索結果 ' : 'に表示中の') + (on ? '未確認メール ' : '確認済みメール ') + n + ' 件' + (on ? 'を、確認済みにします。' : 'の確認済みを解除します。') + 'よろしいですか？'));
      var go = el('button', 'go', '実行'); go.type = 'button'; go.id = 'bulkGo'; go.onclick = function () { runBulk(on, q); };
      var no = el('button', null, 'キャンセル'); no.type = 'button'; no.id = 'bulkNo'; no.onclick = function () { bulkAsk = null; renderList(); };
      box.appendChild(go); box.appendChild(no); box.hidden = false;
      return;
    }
    bulkAsk = null;
    if (n > 0) {
      var b = el('button', null, on ? '一括で確認済みにする（' + n + ' 件）' : '確認済みを一括解除（' + n + ' 件）'); b.type = 'button'; b.id = 'bulkBtn';
      b.title = on ? 'この一覧に表示中の未確認メールを、まとめて確認済みにします（実行前に確認があります）' : 'この一覧に表示中の確認済みメールを、まとめて未確認に戻します（実行前に確認があります）';
      b.onclick = function () { bulkAsk = bulkKey(on, q, n); renderList(); var nb = $('bulkNo'); if (nb) { nb.focus(); } };
      box.appendChild(b); box.hidden = false;
    }
    if (bulkLast && bulkLast.view === view) {
      box.appendChild(el('span', null, bulkLast.rows.length + ' 件' + (bulkLast.on ? 'を確認済みにしました。' : 'の確認済みを解除しました。')));
      var u = el('button', 'undo', '元に戻す'); u.type = 'button'; u.id = 'bulkUndo'; u.onclick = undoBulk;
      box.appendChild(u); box.hidden = false;
    }
  }
  function runBulk(on, q) {
    var list = (!on && hideDone) ? [] : bulkTargets(on);
    bulkAsk = null;
    if (list.length === 0) { renderList(); return; }
    setDoneMany(list, on);
    bulkLast = { view: view, on: on, rows: list };
    sel = -1; if (on) { home = true; }
    refresh();
    $('items').scrollTop = 0;
  }
  function undoBulk() {
    if (!bulkLast) { return; }
    setDoneMany(bulkLast.rows, !bulkLast.on);
    bulkLast = null; bulkAsk = null;
    refresh();
  }
  function shortDate(dt) { var m = /^\d{4}\/(\d\d\/\d\d \d\d:\d\d)$/.exec(String(dt)); return m ? m[1] : String(dt); }
  function renderList() {
    var info = viewInfo(view), box = $('items'), q = norm(query).trim();
    shown = compute();
    $('ltitle').textContent = info.title;
    $('lcount').textContent = shown.length + ' 件' + (q ? '（「' + query.trim() + '」の検索結果）' : '');
    $('lhint').textContent = info.hint || '';
    $('hide').checked = hideDone;
    var hn = $('hidnote'), hidden = 0, hi; hn.textContent = ''; hn.hidden = true;
    if (hideDone) { for (hi = 0; hi < rows.length; hi++) { if (inView(rows[hi], view) && !(q && rows[hi].text.indexOf(q) < 0) && isDone(rows[hi]) && rows[hi].i !== sel) { hidden++; } } }
    if (hidden > 0) {
      hn.appendChild(document.createTextNode('確認済み ' + hidden + ' 件を非表示にしています。'));
      var hb = el('button', null, '表示'); hb.type = 'button'; hb.onclick = function () { hideDone = false; renderList(); if (sel >= 0) { renderDetail(); } };
      hn.appendChild(hb); hn.hidden = false;
    }
    renderBulk(q);
    var other = $('other'); other.textContent = ''; other.hidden = true;
    if (q && view !== 'all') {
      var n = 0; for (var i = 0; i < rows.length; i++) { if (rows[i].text.indexOf(q) >= 0) { n++; } }
      if (n > shown.length) { var ob = el('button', null, 'すべてのメールから検索（' + n + ' 件）'); ob.type = 'button'; ob.onclick = function () { setView('all'); }; other.appendChild(ob); other.hidden = false; }
    }
    box.textContent = '';
    if (shown.length === 0) {
      var em = el('div', 'empty'), total = count(view, false);
      if (q) { em.appendChild(el('b', null, '「' + query.trim() + '」に該当するメールはありません。')); em.appendChild(el('span', null, '検索語を短くするか、「すべてのメール」で検索してください。')); }
      else if (total > 0) { em.appendChild(el('span', 'big', '✔')); em.appendChild(el('b', null, 'この分類のメールは、すべて確認済みです。')); em.appendChild(el('span', null, '上の「表示」を押すと、再度確認できます。')); }
      else if (view === 'g:todo') { em.appendChild(el('span', 'big', '✔')); em.appendChild(el('b', null, '対応が必要なメールはありません。')); em.appendChild(el('span', null, '「確認推奨」のメールも、お時間のあるときにご確認ください。')); }
      else { em.appendChild(el('b', null, 'この分類に該当するメールはありません。')); }
      box.appendChild(em);
      return;
    }
    var frag = document.createDocumentFragment();
    shown.forEach(function (r) {
      var it = el('div', 'it' + (r.i === sel ? ' sel' : '') + (isDone(r) ? ' done' : ''));
      it.setAttribute('data-i', String(r.i));
      var ck = el('button', 'ck' + (isDone(r) ? ' on' : ''), '✔'); ck.type = 'button';
      ck.title = isDone(r) ? '確認済みを解除' : '確認済みにする（この画面内のメモです）';
      ck.setAttribute('aria-label', ck.title);
      ck.onclick = function (ev) { ev.stopPropagation(); toggleDone(r); };
      it.appendChild(ck);
      var b = el('div', 'itb'), r1 = el('div', 'r1');
      r1.appendChild(el('span', 'b k-' + r.s.kind, r.s.label));
      r1.appendChild(el('span', 'from', r.from || '（差出人なし）'));
      r1.appendChild(el('span', 'dt', shortDate(r.dt)));
      b.appendChild(r1);
      b.appendChild(el('div', 'r2', r.subj || '（件名なし）'));
      b.appendChild(el('div', 'r3', r.att ? '添付：' + r.att : (r.why || '')));
      it.appendChild(b);
      it.onclick = function () { select(r.i, true); };
      frag.appendChild(it);
    });
    box.appendChild(frag);
  }

  // ---- 右：内容
  function field(box, name, value, asList) {
    value = String(value == null ? '' : value).trim();
    if (!value) { return; }
    var f = el('div', 'f'); f.appendChild(el('div', 'k', name));
    var v = el('div', 'v');
    var parts = asList ? value.split(/\s+[\/／]\s+/).filter(function (x) { return x; }) : [];
    if (parts.length > 1) { var ul = el('ul'); parts.forEach(function (p) { ul.appendChild(el('li', null, p)); }); v.appendChild(ul); }
    else { v.textContent = value; }
    f.appendChild(v); box.appendChild(f);
  }
  function renderOverview(d) {
    var ov = el('div', 'ov');
    var bar = el('div', 'dbar'); var bk = el('button', 'sbtn back', '一覧を表示 →'); bk.type = 'button'; bk.onclick = function () { document.body.classList.remove('showd'); }; bar.appendChild(el('span', 'sp'));
    var oh = el('button', 'pbtn', '◀ 閉じる'); oh.type = 'button'; oh.id = 'ovHide'; oh.title = '対応状況を閉じる'; oh.onclick = function () { setPanel('noov', true); }; bar.appendChild(oh);
    bar.appendChild(bk); ov.appendChild(bar);
    ov.appendChild(el('h2', null, '対応状況'));
    var steps = stepList(), firstOpen = -1, k;
    for (k = 0; k < steps.length; k++) { if (steps[k].left > 0) { firstOpen = k; break; } }
    if (steps.length === 0) {
      var fin0 = el('div', 'allok'); fin0.appendChild(el('span', 'big', '✔')); fin0.appendChild(el('b', null, '対応が必要なメールはありません。')); ov.appendChild(fin0);
    } else {
      ov.appendChild(el('p', 'lead', firstOpen < 0 ? 'すべて確認済みです。' : '上から順に対応してください。「開始」を押すと、未確認のメールが順に表示されます。'));
      var sl = el('div', 'steps');
      steps.forEach(function (st, n) {
        if (st.group === 'maybe' && (n === 0 || steps[n - 1].group !== 'maybe')) { sl.appendChild(el('div', 'later', '以下は優先度：低（お時間のあるときにご確認ください）')); }
        var c = el('div', 'step' + (st.left === 0 ? ' fin' : '') + (n === firstOpen ? ' now' : ''));
        c.appendChild(el('span', 'num', st.left === 0 ? '✔' : String(n + 1)));
        var mid = el('div', 'smid');
        var h = el('div', 'st1'); h.appendChild(el('b', null, st.sub)); h.appendChild(el('span', 'cnt', st.left === 0 ? st.total + ' 件すべて確認済み' : '未確認 ' + st.left + ' 件' + (st.left !== st.total ? '（全 ' + st.total + ' 件）' : '')));
        mid.appendChild(h); mid.appendChild(el('div', 'st2', STEP[st.sub] || SUBHINT[st.sub] || ''));
        c.appendChild(mid);
        var go = el('button', 'btn' + (n === firstOpen ? ' pri' : ''), st.left === 0 ? '再確認' : (st.left !== st.total ? '再開 →' : '開始 →')); go.type = 'button';
        go.onclick = function () { startStep(st.view); };
        c.appendChild(go);
        sl.appendChild(c);
      });
      ov.appendChild(sl);
    }
    var okn = count('g:ok', false);
    var okp = el('p', 'okline'); okp.appendChild(document.createTextNode('対応不要：' + okn + ' 件　'));
    if (okn > 0) { var okb = el('button', 'lnk', '表示'); okb.type = 'button'; okb.onclick = function () { setView('g:ok'); document.body.classList.remove('showd'); }; okp.appendChild(okb); }
    ov.appendChild(okp);
    var res = el('details', 'card res'); res.appendChild(el('summary', null, '今回のコピー結果'));
    res.open = !ui.copyClosed; res.ontoggle = function () { ui.copyClosed = !res.open; saveUi(); };
    var lines = meta.lines || [];
    if (lines.length > 0) {
      var cl = el('ul', 'cplist'); lines.forEach(function (t) { if (t) { cl.appendChild(el('li', null, t)); } }); res.appendChild(cl);
      if (meta.place) { res.appendChild(el('p', 'tip', meta.place)); }
    } else { res.appendChild(el('p', 'sent', meta.copy || 'コピーしたメールはありません。')); }
    ov.appendChild(res);
    var more = el('details', 'card more'); more.appendChild(el('summary', null, '詳細・操作方法'));
    more.open = !!ui.moreOpen; more.ontoggle = function () { ui.moreOpen = more.open; saveUi(); };
    more.appendChild(el('h3', null, '処理内容'));
    var ul = el('ul');
    if (lines.length > 0 && meta.copy) { ul.appendChild(el('li', null, meta.copy)); }
    (meta.notes || []).forEach(function (t) { if (t) { ul.appendChild(el('li', null, t)); } }); more.appendChild(ul);
    more.appendChild(el('h3', null, '操作方法'));
    var ol = el('ol');
    ['ホームの「開始」を押すと、その分類の未確認メールが順に表示されます。「要対応」から順に対応してください。',
      'メールを選択すると、右側に対応内容と判定理由が表示されます。',
      '「Outlook でメールを開く」で、該当メールが開きます（ブラウザーに「開きますか」と表示された場合は「開く」を押してください）。',
      '対応が完了したら「確認済みにして次へ」を押します。次の未確認メールに進み、分類内がすべて完了するとホームに戻ります。',
      '分類内のメールをまとめて確認済みにする場合は、その分類を開き、一覧上部の「一括で確認済みにする」を押します（表示中のメールが対象です。直後であれば「元に戻す」で取り消せます）。',
      '確認済みのメールは、次回以降も一覧では非表示になります。一覧上部の「表示」で、いつでも再表示できます。',
      '確認済みの記録は、この PC のこの画面内にのみ保存されます。Outlook のメールは変更されません。誤って押した場合は、もう一度押すと解除されます。',
      '対応状況は、ホームでのみ表示されます。分類を開いている間は、選択したメールの内容のみを表示します。左の「ホーム」で、いつでも対応状況に戻れます。',
      '分類パネル・一覧パネル・対応状況は「◀ 閉じる」で閉じられます。「＋分類を表示」「＋一覧を表示」「＋対応状況を表示」で再表示できます。',
      'キーボード操作：↑↓ で前後のメール、スペースで「確認済みにして次へ」、Enter でメールを開く。'
    ].forEach(function (t) { ol.appendChild(el('li', null, t)); });
    more.appendChild(ol);
    if (!lsOk) { more.appendChild(el('p', 'tip', '※ このブラウザーでは確認済みの記録を保存できません。画面を閉じると記録は消えます。')); }
    more.appendChild(el('h3', null, 'その他の表示形式'));
    var ful = el('ul');
    if (meta.table) { var li = el('li'); var a = el('a', null, '一覧表で表示（旧画面）'); a.href = encodeURIComponent(meta.table); a.target = '_blank'; a.rel = 'noopener'; li.appendChild(a); li.appendChild(document.createTextNode('：全件を 1 つの表で確認する場合')); ful.appendChild(li); }
    if (meta.csv) { ful.appendChild(el('li', null, 'Excel で確認する場合：同じフォルダの「' + meta.csv + '」')); }
    more.appendChild(ful);
    ov.appendChild(more);
    ov.appendChild(el('div', 'ver', (meta.made ? '作成日時：' + meta.made : '') + (meta.version ? '　バージョン：' + meta.version : '')));
    d.appendChild(ov);
  }
  // 「やること」の行（まとめた分類ごと。メールがある分類だけ）
  function stepList() {
    var out = [], seen = {};
    states.forEach(function (s) {
      if (!s.sub || s.group === 'ok') { return; }
      var v = 'u:' + s.group + '|' + s.sub;
      if (seen[v]) { return; }
      seen[v] = true;
      var total = count(v, false);
      if (total > 0) { out.push({ view: v, sub: s.sub, group: s.group, total: total, left: count(v, true) }); }
    });
    return out;
  }
  // その分類を開いて、まだ見ていない、いちばん上のメールをえらぶ
  function startStep(v) {
    view = v; sel = -1; query = ''; $('q').value = ''; $('sbox').className = 'search';
    hideDone = prefHide; bulkAsk = null; bulkLast = null;
    shown = compute();
    if (shown.length === 0 && hideDone) { hideDone = false; $('hide').checked = false; shown = compute(); }   // 全部確認ずみの分類を、もう一度見るとき
    var pick = -1, k;
    for (k = 0; k < shown.length; k++) { if (!isDone(shown[k])) { pick = shown[k].i; break; } }
    if (pick < 0 && shown.length > 0) { pick = shown[0].i; }
    sel = pick; home = (sel < 0);
    refresh();
    if (sel >= 0) { select(sel, true); }
  }
  function renderDetail() {
    var d = $('detail'); d.textContent = ''; d.scrollTop = 0;
    if (sel >= 0) { home = false; }
    if (home) { document.body.classList.add('home'); } else { document.body.classList.remove('home'); }
    if (sel < 0) {
      if (home) { renderOverview(d); return; }
      // 分類を開いていて、メールをえらんでいない：何も出さない（分類パネルをかくしているときだけ、ホームへもどるボタンを出す）
      var eb = el('div', 'dbar'); var eh = el('button', 'sbtn homebtn', 'ホーム'); eh.type = 'button'; eh.onclick = goHome; eb.appendChild(eh); d.appendChild(eb);
      return;
    }
    var r = rows[sel], pos = -1, i;
    for (i = 0; i < shown.length; i++) { if (shown[i].i === sel) { pos = i; break; } }
    var bar = el('div', 'dbar');
    var bk = el('button', 'sbtn back', '← 一覧に戻る'); bk.type = 'button'; bk.onclick = function () { document.body.classList.remove('showd'); }; bar.appendChild(bk);
    var hm = el('button', 'sbtn homebtn', 'ホーム'); hm.type = 'button'; hm.onclick = goHome; bar.appendChild(hm);
    var pv = el('button', 'sbtn', '↑ 前へ'); pv.type = 'button'; pv.disabled = pos <= 0; pv.onclick = function () { move(-1); }; bar.appendChild(pv);
    var nx = el('button', 'sbtn', '↓ 次へ'); nx.type = 'button'; nx.disabled = pos < 0 || pos >= shown.length - 1; nx.onclick = function () { move(1); }; bar.appendChild(nx);
    if (pos >= 0) { bar.appendChild(el('span', null, (pos + 1) + ' ／ ' + shown.length + ' 件')); }
    bar.appendChild(el('span', 'sp'));
    if (r.no) { bar.appendChild(el('span', null, '番号 ' + r.no)); }
    d.appendChild(bar);
    d.appendChild(el('span', 'b k-' + r.s.kind, r.s.label));
    d.appendChild(el('h2', 'dtitle', r.subj || '（件名なし）'));
    var m = el('div', 'dmeta');
    m.appendChild(el('span', null, r.from || '（差出人なし）'));
    if (r.dt) { m.appendChild(el('span', null, r.dt)); }
    if (r.fo) { m.appendChild(el('span', null, 'フォルダ：' + r.fo)); }
    d.appendChild(m);
    var td = el('div', 'todo k-' + r.s.kind);
    td.appendChild(el('h3', null, r.s.group === 'ok' ? '対応内容：なし' : '対応内容'));
    td.appendChild(el('p', null, r.s.todo || 'メールを開いて、内容をご確認ください。'));
    d.appendChild(td);
    var acts = el('div', 'acts');
    if (r.href && /^seikyumail:[0-9A-Fa-f]{16,2000}(\.[0-9A-Fa-f]{16,4000})?$/.test(r.href)) {
      var a = el('a', 'btn pri', 'Outlook でメールを開く'); a.href = r.href; a.id = 'openmail'; acts.appendChild(a);
    }
    var on = isDone(r);
    var cb = el('button', 'btn' + (on ? ' okon' : ' ok'), on ? '✔ 確認済み（クリックで解除）' : '確認済みにして次へ'); cb.type = 'button'; cb.onclick = function () { doneAndNext(r); };
    acts.appendChild(cb);
    d.appendChild(acts);
    d.appendChild(el('p', 'tip', 'メールが開かない場合は、Outlook が起動しているかをご確認ください。改善しない場合は、「未処理チェック.bat」を再度実行してください（ボタンの登録を自動でやり直します）。'));
    var fs = el('div', 'fields');
    field(fs, '判定理由', r.why, true);
    field(fs, '添付ファイル', r.att, true);
    field(fs, 'コピー先', r.cp, false);
    field(fs, '保存先ファイル', r.sf, true);
    field(fs, '担当者の処理状況', String(r.hum || '').replace(/^まだ/, '未処理').replace(/^済み/, '処理済み'), false);
    field(fs, 'ツールの判定', r.mt, false);
    field(fs, '分類項目', r.cat, false);
    if (fs.childNodes.length > 0) { d.appendChild(fs); }
  }

  // ---- 動き
  function refresh() { renderSide(); renderProg(); renderList(); renderDetail(); }
  function goHome() { home = true; sel = -1; document.body.classList.add('showd'); refresh(); }
  function setView(v) { view = v; sel = -1; home = false; document.body.classList.remove('showd'); hideDone = prefHide; bulkAsk = null; bulkLast = null; if (document.body.classList.contains('nolist')) { setPanel('nolist', false); } refresh(); $('items').scrollTop = 0; }
  function select(i, narrowOpen) {
    var wasHome = home;
    sel = i; home = false;
    if (wasHome) { renderSide(); }
    if (narrowOpen) { document.body.classList.add('showd'); }
    var its = $('items').children, k;
    for (k = 0; k < its.length; k++) { if (its[k].getAttribute('data-i') === String(i)) { its[k].classList.add('sel'); if (its[k].scrollIntoView) { its[k].scrollIntoView({ block: 'nearest' }); } } else { its[k].classList.remove('sel'); } }
    renderDetail();
  }
  function move(step) {
    if (shown.length === 0) { return; }
    var pos = -1, i; for (i = 0; i < shown.length; i++) { if (shown[i].i === sel) { pos = i; break; } }
    var np = pos < 0 ? (step > 0 ? 0 : shown.length - 1) : pos + step;
    if (np < 0 || np >= shown.length) { return; }
    select(shown[np].i, document.body.classList.contains('showd'));
  }
  function doneAndNext(r) {
    if (isDone(r)) { toggleDone(r); return; }
    bulkAsk = null; bulkLast = null;
    var pos = -1, k, next = -1;
    for (k = 0; k < shown.length; k++) { if (shown[k].i === r.i) { pos = k; break; } }
    setDone(r, true);
    for (k = pos + 1; k < shown.length; k++) { if (!isDone(shown[k])) { next = shown[k].i; break; } }
    if (next < 0) { for (k = 0; k < pos; k++) { if (!isDone(shown[k])) { next = shown[k].i; break; } } }
    var top = $('items').scrollTop;
    if (next >= 0) { sel = next; refresh(); $('items').scrollTop = top; select(sel, document.body.classList.contains('showd')); }
    else { goHome(); }   // この分類は終わり。ホーム（対応状況）へ
  }
  function toggleDone(r) {
    bulkAsk = null; bulkLast = null;
    setDone(r, !isDone(r));
    var top = $('items').scrollTop;
    renderSide(); renderProg(); renderList(); renderDetail();
    $('items').scrollTop = top;
  }
  $('q').addEventListener('input', function () { if (document.body.classList.contains('nolist')) { setPanel('nolist', false); } query = this.value; $('sbox').className = 'search' + (query ? ' has' : ''); renderList(); if (sel >= 0) { renderDetail(); } });
  $('qx').onclick = function () { $('q').value = ''; query = ''; $('sbox').className = 'search'; renderList(); if (sel >= 0) { renderDetail(); } $('q').focus(); };
  $('sort').onchange = function () { sortBy = this.value; renderList(); if (sel >= 0) { renderDetail(); } };
  $('hide').onchange = function () { hideDone = this.checked; prefHide = hideDone; ui.hide = hideDone; saveUi(); renderList(); if (sel >= 0) { renderDetail(); } };
  function syncDone() {
    var m;
    if (!lsOk) { return; }   // 保存できないときは、この画面の中の印を守る
    try { m = readDone(); } catch (e) { return; }
    if (JSON.stringify(m) === JSON.stringify(done)) { return; }
    done = m; bulkAsk = null; bulkLast = null;
    var top = $('items').scrollTop;
    refresh();
    $('items').scrollTop = top;
  }
  window.addEventListener('storage', function (ev) { if (!ev.key || ev.key === LS) { syncDone(); } });
  window.addEventListener('focus', syncDone);
  document.addEventListener('visibilitychange', function () { if (!document.hidden) { syncDone(); } });
  $('sideOpen').onclick = function () { setPanel('noside', false); };
  $('listOpen').onclick = function () { setPanel('nolist', false); };
  $('listHide').onclick = function () { setPanel('nolist', true); };
  $('ovOpen').onclick = function () { setPanel('noov', false); };
  document.addEventListener('keydown', function (ev) {
    var t = ev.target, tag = t && t.tagName ? t.tagName.toLowerCase() : '';
    var asking = !!$('bulkGo');
    if (ev.key === 'Escape') { if (asking) { bulkAsk = null; renderList(); } else if (tag === 'input' && query) { $('qx').onclick(); } else if (document.body.classList.contains('showd')) { document.body.classList.remove('showd'); } return; }
    if (tag === 'input' || tag === 'select' || tag === 'textarea') { return; }
    if (ev.ctrlKey || ev.altKey || ev.metaKey) { return; }
    if (asking && (ev.key === ' ' || ev.key === 'Spacebar' || ev.key === 'Enter')) { if (tag !== 'button' && tag !== 'a') { ev.preventDefault(); } return; }
    if (ev.key === 'ArrowDown' || ev.key === 'j') { ev.preventDefault(); move(1); }
    else if (ev.key === 'ArrowUp' || ev.key === 'k') { ev.preventDefault(); move(-1); }
    else if (ev.key === ' ' || ev.key === 'Spacebar') { if (sel >= 0 && tag !== 'button' && tag !== 'a') { ev.preventDefault(); doneAndNext(rows[sel]); } }
    else if (ev.key === 'Enter') { if (sel >= 0 && tag !== 'button' && tag !== 'a') { var a = $('openmail'); if (a) { ev.preventDefault(); a.click(); } } }
    else if (ev.key === '/') { ev.preventDefault(); $('q').focus(); }
  });

  // ---- はじめの表示
  $('sub').textContent = meta.sub || '';
  if (meta.fatal) { var al = $('alert'); al.hidden = false; al.textContent = '※ ' + meta.fatal + '　表示は停止時点までの結果です。Outlook を再起動のうえ、再度実行してください。'; }
  // アプリの窓（アドレスバーのない窓）で開いたときに、窓が小さければ、画面いっぱいに広げる（ふつうのタブでは何も起きない）
  try { if (window.outerWidth && window.outerWidth < 1200 && window.screen && window.screen.availWidth >= 1200) { window.moveTo(0, 0); window.resizeTo(window.screen.availWidth, window.screen.availHeight); } } catch (e) { }
  if (ui.noside) { document.body.classList.add('noside'); }
  if (ui.nolist) { document.body.classList.add('nolist'); }
  if (ui.noov) { document.body.classList.add('noov'); }
  document.body.classList.add('showd');
  refresh();
})();
</script>
</body></html>
'@
    $page = $page.Replace('/*DATA*/', $data)
    [System.IO.File]::WriteAllText($HtmlPath, $page, (New-Object System.Text.UTF8Encoding($true)))
}
# ==== 未処理チェックの画面（アプリのような画面） ここまで ====
# 一覧の画面を開く。$AppWindow が $true のときは、Edge の「アプリの窓」（アドレスバーやタブのない窓）で開く。できないときは、いつものブラウザーで開く
function Open-ResultPage {
    param([string]$Path, [bool]$AppWindow = $false)
    if ($AppWindow) {
        try {
            $pageUri = ([System.Uri]$Path).AbsoluteUri
            if ($pageUri -like 'file:*') {
                Start-Process -FilePath 'msedge.exe' -ArgumentList ('--app=' + $pageUri) -ErrorAction Stop
                return
            }
        } catch { }
    }
    try { Start-Process -FilePath $Path } catch { }
}
function Write-Report {
    param($Rows, [string]$HtmlPath, [string]$CsvPath, [string]$Title, [string]$Note, [string[]]$Cols = @(), $TopRows = @(), [string]$TopTitle = '', [string[]]$TopCols = @(), $TopBoxes = @(), [string[]]$CsvExtra = @(), [string]$IdsPath = '')
    $cols = @($Cols)
    if ($cols.Count -eq 0) { $cols = @('人の処理', '判定', '理由', '受信日時', '差出人', '件名', '分類項目', 'フラグ', '請求日', 'コピー先', '格納先', '添付ファイル', '格納するファイル名', '結果') }
    # メールを開くための番号（メールの行に、上から順に付ける）
    $noMap = @{}
    $idLines = New-Object System.Collections.Generic.List[string]
    $no = 0
    foreach ($r in $Rows) {
        $eid = [string]$r.EntryID
        if (-not $eid -or $noMap.ContainsKey($eid)) { continue }
        $no++
        $noMap[$eid] = $no
        $idLines.Add(([string]$no + "`t" + $eid + "`t" + [string]$r.StoreID))
    }
    $hasNo = ($noMap.Count -gt 0)
    # CSV：一覧の列に加えて、「番号」（画面・一覧表の番号と同じ）と、「リンクURL」（メールの中の、請求書を受け取るリンク）を載せる
    $csvCols = @()
    if ($hasNo) { $csvCols += @{ Name = '番号'; Expression = { $ce = [string]$_.EntryID; if ($ce -and $noMap.ContainsKey($ce)) { $noMap[$ce] } else { '' } } } }
    $csvCols += $cols
    # CSV にだけ載せる列（画面が横に長くなりすぎないように、画面には出さない列）
    foreach ($xc in @($CsvExtra)) { if ($xc -and $cols -notcontains $xc) { $csvCols += $xc } }
    if (@($Rows | Where-Object { $_.リンクURL }).Count -gt 0) { $csvCols += 'リンクURL' }
    $Rows | Select-Object $csvCols | Export-Csv -LiteralPath $CsvPath -NoTypeInformation -Encoding UTF8

    # ---- ここから HTML ----
    # 画面に出す列：どの行も空の列は出さない。並びは「判定など → 受信日時・差出人・件名 → 理由 → そのほか」（CSV の並びは変えない）
    $shown = @()
    foreach ($c in $cols) {
        $any = $false
        foreach ($r in $Rows) { if ([string]$r.$c) { $any = $true; break } }
        if ($any) { $shown += $c }
    }
    if ($shown.Count -eq 0) { $shown = $cols }
    $headCols = @('確認', '人の処理', '保存', '照合', '採点', '優先度', '判定', '結果')
    $mailCols = @('受信日時', '差出人', '件名')
    $moreCols = @('分類項目', '控えの分類項目', 'フラグ', '差出人の区分', '請求日', '格納先', '見出し')   # はじめは隠しておく列（「くわしい列」）
    $disp = @()
    foreach ($c in $headCols) { if ($shown -contains $c) { $disp += $c } }
    foreach ($c in $mailCols) { if ($shown -contains $c) { $disp += $c } }
    foreach ($c in $shown) { if ($disp -notcontains $c -and $moreCols -notcontains $c) { $disp += $c } }
    $hasMore = $false
    foreach ($c in $shown) { if ($disp -notcontains $c) { $disp += $c; $hasMore = $true } }
    $badgeCols = @('確認', '人の処理', '保存', '照合', '採点', '優先度', '判定', '結果')
    $colClass = @{ '受信日時' = 'dt'; '差出人' = 'from'; '件名' = 'subj'; '理由' = 'why'; '添付ファイル' = 'att'; '格納するファイル名' = 'att'; 'コピー先' = 'cp'; '保存先のファイル' = 'att'; 'フォルダ' = 'nw'; 'フラグ' = 'nw'; '見立て' = 'mt' }

    # 画面の中の小さなプログラム（さがす・並べ替え・行を開く）。動かせない環境でも、一覧と絞り込みのボタンは使える
    $js = @'
(function(){
var d=document,b=d.body;b.className+=' js';
var t=d.querySelector('table.main');if(!t)return;
var tb=t.tBodies[0],rows=[].slice.call(tb.rows);
var q=d.getElementById('q'),cnt=d.getElementById('cnt'),none=d.getElementById('none');
function upd(){var n=0;for(var i=0;i<rows.length;i++){if(rows[i].offsetParent!==null)n++;}
if(cnt)cnt.textContent=n+' / '+rows.length;if(none)none.style.display=n?'none':'block';}
function norm(s){return (s||'').toLowerCase().replace(/\s+/g,'');}
if(q){q.addEventListener('input',function(){var w=norm(q.value);
for(var i=0;i<rows.length;i++){var r=rows[i];if(!r._t)r._t=norm(r.textContent);
if(!w||r._t.indexOf(w)>=0)r.classList.remove('h');else r.classList.add('h');}upd();});}
var rs=d.getElementById('reset');
if(rs){rs.addEventListener('click',function(){if(q)q.value='';
for(var i=0;i<rows.length;i++)rows[i].classList.remove('h');
var a=d.querySelectorAll('input.fr');for(var j=0;j<a.length;j++){if(/a$/.test(a[j].id))a[j].checked=true;}upd();});}
var fr=d.querySelectorAll('input.fr');for(var k=0;k<fr.length;k++)fr[k].addEventListener('change',upd);
var mc=d.getElementById('morecols');if(mc)mc.addEventListener('change',upd);
tb.addEventListener('click',function(e){var x=e.target;
while(x&&x!==tb){if(x.tagName==='A')return;if(x.tagName==='TR')break;x=x.parentNode;}
if(!x||x===tb)return;var s=window.getSelection?String(window.getSelection()):'';if(s)return;
x.classList.toggle('open');});
var ths=t.tHead?t.tHead.rows[0].cells:[];
function key(r,i){var c=r.cells[i];var s=c?c.textContent.replace(/^\s+|\s+$/g,''):'';return s;}
for(var h=0;h<ths.length;h++){(function(i){var th=ths[i];th.addEventListener('click',function(){
var asc=th.getAttribute('data-s')!=='a';
for(var m=0;m<ths.length;m++)ths[m].removeAttribute('data-s');
th.setAttribute('data-s',asc?'a':'d');
var num=th.className.indexOf('no')>=0;
rows.sort(function(x,y){var a=key(x,i),c=key(y,i);var v;
if(num){v=(parseFloat(a)||0)-(parseFloat(c)||0);}else{v=a<c?-1:(a>c?1:0);}
return asc?v:-v;});
for(var n=0;n<rows.length;n++)tb.appendChild(rows[n]);});})(h);}
upd();
})();
'@
    $js = ($js -replace "`r`n", "`n").Trim()
    $jsHash = ''
    try {
        $sha = [System.Security.Cryptography.SHA256]::Create()
        $jsHash = [Convert]::ToBase64String($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($js)))
        $sha.Dispose()
    } catch { $jsHash = '' }
    $csp = "default-src 'none'; style-src 'unsafe-inline'"
    if ($jsHash) { $csp += "; script-src 'sha256-$jsHash'" }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<!doctype html>' + "`n" + '<html lang="ja"><head><meta charset="utf-8">' + "`n")
    [void]$sb.Append('<meta http-equiv="Content-Security-Policy" content="' + $csp + '">' + "`n")
    [void]$sb.Append('<meta name="viewport" content="width=device-width,initial-scale=1">' + "`n")
    [void]$sb.Append('<title>' + (ConvertTo-HtmlText $Title) + '</title>' + "`n")
    [void]$sb.Append(@'
<style>
*{box-sizing:border-box}
body{margin:0;padding:20px 24px 48px;background:#f3f4f7;color:#1c2330;font:14px/1.6 "Yu Gothic UI","Meiryo","Hiragino Kaku Gothic ProN",sans-serif}
a{color:#0b57d0}
h1{font-size:22px;margin:0 0 6px;font-weight:700}
h2{font-size:16px;margin:26px 0 8px;font-weight:700}
.note{margin:0 0 14px;padding:10px 14px;background:#fff;border:1px solid #dfe3e9;border-left:4px solid #5b6b84;border-radius:6px;color:#333b4a}
.note .notelead{margin:0;font-weight:600;color:#1f2733}
.note ul{margin:6px 0 0;padding-left:20px}
.note li{margin:3px 0}
details.help{margin:0 0 14px;background:#fff;border:1px solid #dfe3e9;border-radius:6px}
details.help summary{padding:8px 14px;cursor:pointer;color:#0b57d0}
details.help ul{margin:0;padding:2px 14px 12px 34px;color:#333b4a}
details.help li{margin:2px 0}
.fr,.cb{position:absolute;opacity:0;pointer-events:none}
.cards{display:flex;flex-wrap:wrap;gap:10px;margin:0 0 12px}
.card{display:block;min-width:150px;max-width:260px;flex:1 1 150px;padding:10px 14px;background:#fff;border:1px solid #dfe3e9;border-top:4px solid #9aa3b2;border-radius:8px;cursor:pointer}
.card:hover{border-color:#8f99ab}
.card .n{display:block;font-size:26px;line-height:1.2;font-weight:700}
.card .n small{font-size:13px;font-weight:400;color:#5d6473;margin-left:2px}
.card .t{display:block;font-weight:700}
.card .s{display:block;font-size:12px;color:#5d6473;line-height:1.4}
.card.k-do{border-top-color:#2e9c4f}.card.k-chk{border-top-color:#d9a400}.card.k-lnk{border-top-color:#2f6fde}
.card.k-man{border-top-color:#e0711b}.card.k-err{border-top-color:#d43a34}.card.k-done{border-top-color:#8d96a6}
.card.k-skip{border-top-color:#b8bfca}.card.k-out{border-top-color:#c9ced7}.card.k-all{border-top-color:#1c2330}
.bar{display:flex;flex-wrap:wrap;align-items:center;gap:10px;margin:0 0 10px;padding:10px 14px;background:#fff;border:1px solid #dfe3e9;border-radius:8px}
.bar .jsonly{display:none}
.js .bar .jsonly{display:inline-flex;align-items:center;gap:6px}
#q{width:280px;max-width:60vw;padding:6px 10px;font:inherit;border:1px solid #aab2c0;border-radius:6px}
#reset{padding:6px 12px;font:inherit;background:#f3f4f7;border:1px solid #aab2c0;border-radius:6px;cursor:pointer}
#reset:hover{background:#e6e9ef}
.tog{display:inline-block;padding:5px 12px;border:1px solid #aab2c0;border-radius:6px;background:#f3f4f7;cursor:pointer}
.tog .on{display:none}
#morecols:checked~.bar .tog{background:#1c2330;color:#fff;border-color:#1c2330}
#morecols:checked~.bar .tog .on{display:inline}
#morecols:checked~.bar .tog .off{display:none}
#morecols:not(:checked)~table.main .x{display:none}
details.flt{flex:1 1 100%;margin:0}
details.flt summary{cursor:pointer;color:#0b57d0}
details.flt div{margin:6px 0 0}
details.flt b{display:inline-block;min-width:8em}
.pill{display:inline-block;margin:2px 4px 2px 0;padding:1px 10px;border:1px solid #b9c0cc;border-radius:12px;cursor:pointer;background:#f5f6f8}
#none{display:none;margin:10px 0;padding:14px;background:#fff;border:1px dashed #aab2c0;border-radius:8px;color:#5d6473}
table{border-collapse:separate;border-spacing:0;width:100%;background:#fff;border:1px solid #dfe3e9;border-radius:8px}
th,td{padding:7px 9px;text-align:left;vertical-align:top;border-bottom:1px solid #e6e9ee;word-break:break-word;overflow-wrap:anywhere}
th{position:sticky;top:0;z-index:2;background:#e9edf3;white-space:nowrap;font-weight:700;border-bottom:1px solid #cfd5de}
.js table.main th{cursor:pointer}
.js table.main th:hover{background:#dde3ec}
th[data-s=a]:after{content:" ▲";font-size:11px}
th[data-s=d]:after{content:" ▼";font-size:11px}
tr.r:hover td{background:#f6f8fb}
tr.r.h{display:none}
td.no{white-space:nowrap;text-align:right;color:#5d6473}
td.dt,td.nw{white-space:nowrap}
td.from{min-width:7em}td.subj{min-width:10em}td.why{min-width:11em}td.att{min-width:9em}td.cp{min-width:7em}td.mt{min-width:7.5em}
td.bc{white-space:nowrap}
.js tr.r{cursor:pointer}
.js tr.r:not(.open) td .c{display:-webkit-box;-webkit-box-orient:vertical;-webkit-line-clamp:3;overflow:hidden}
.b{display:inline-block;padding:1px 9px;border-radius:11px;font-weight:700;font-size:13px;white-space:nowrap;background:#eceff3;color:#3b4454}
.b.do{background:#dff3e3;color:#1c6b33}.b.chk{background:#fff0bf;color:#735300}.b.lnk{background:#e0ebff;color:#1a4fb0}
.b.man{background:#ffe2cc;color:#9a4508}.b.err{background:#fddcda;color:#b3261e}.b.done{background:#e6e9ee;color:#4c5565}
.b.skip{background:#eef0f3;color:#6a7282}.b.out{background:#f1f2f5;color:#7a808c;font-weight:400}.b.hot{background:#d43a34;color:#fff}
.b.hdone{background:#1f7a5c;color:#fff}.b.hdone:before{content:"✔ "}
.b.hyet{background:#fff;color:#b45309;box-shadow:inset 0 0 0 2px #e0711b}.b.hyet:before{content:"● "}
.b.hcat{background:#fff0bf;color:#735300}.b.hcat:before{content:"▲ "}
.hum .seg.hcat{border-color:#d9a400;color:#735300;background:#fff}
.hum{display:flex;flex-wrap:wrap;align-items:center;gap:8px;margin:0 0 12px;padding:8px 14px;background:#fff;border:1px solid #dfe3e9;border-radius:8px}
.hum>b{margin-right:4px}
.hum .seg{display:inline-block;padding:5px 14px;border:1px solid #aab2c0;border-radius:6px;background:#f3f4f7;cursor:pointer;font-weight:700}
.hum .seg small{font-weight:400;margin-left:4px}
.hum .seg.hdone{border-color:#1f7a5c;color:#1f7a5c;background:#fff}.hum .seg.hyet{border-color:#e0711b;color:#b45309;background:#fff}
.hum .hint{color:#5d6473;font-size:12px}
td.bc .b.hdone+small{white-space:nowrap;min-width:0}
td.bc small{display:block;margin-top:2px;font-size:12px;color:#5d6473;white-space:normal;min-width:7em}
tr.k-do td:first-child{box-shadow:inset 4px 0 0 #2e9c4f}
tr.k-chk td:first-child{box-shadow:inset 4px 0 0 #d9a400}
tr.k-lnk td:first-child{box-shadow:inset 4px 0 0 #2f6fde}
tr.k-man td:first-child{box-shadow:inset 4px 0 0 #e0711b}
tr.k-err td:first-child{box-shadow:inset 4px 0 0 #d43a34}
tr.k-hot td:first-child{box-shadow:inset 4px 0 0 #d43a34}
tr.k-hot td{background:#fff5f4}
tr.k-done td,tr.k-out td,tr.k-skip td{color:#6a7282}
tr.k-done td a,tr.k-out td a,tr.k-skip td a{color:#5677b8}
.topbox{margin:0 0 18px;padding:12px 14px 14px;background:#fff5f4;border:1px solid #f0b8b4;border-left:4px solid #d43a34;border-radius:8px}
.topbox h2{margin:0 0 8px;color:#b3261e}
.topbox table{border-color:#f0c9c6}
.topbox th{position:static;background:#fbe3e1}
.topbox p.lead{margin:0 0 8px;color:#333b4a}
.topbox details summary{cursor:pointer;color:#0b57d0;margin:0 0 8px}
.topbox.amber{background:#fff9e8;border-color:#ecd28a;border-left-color:#d9a400}
.topbox.amber h2{color:#735300}.topbox.amber table{border-color:#ecdca6}.topbox.amber th{background:#fbefc7}
.topbox.amber .b.out{background:#fddcda;color:#b3261e;font-weight:700}
.topbox.blue{background:#f2f6ff;border-color:#bcd0f5;border-left-color:#2f6fde}
.topbox.blue h2{color:#1a4fb0}.topbox.blue table{border-color:#c9d9f6}.topbox.blue th{background:#e0ebff}
@media print{body{background:#fff;padding:0}.bar,.cards,details.help{display:none}th{position:static}}
</style></head><body>
'@)
    [void]$sb.Append("<h1>$(ConvertTo-HtmlText $Title)</h1>")
    if ($Note) {
        $noteLines = @(([string]$Note) -split "`n" | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
        if ($noteLines.Count -le 1) { [void]$sb.Append("<p class=""note"">$(ConvertTo-HtmlText $Note)</p>") }
        else {
            [void]$sb.Append("<div class=""note""><p class=""notelead"">$(ConvertTo-HtmlText $noteLines[0])</p><ul>")
            for ($ni = 1; $ni -lt $noteLines.Count; $ni++) { [void]$sb.Append("<li>$(ConvertTo-HtmlText $noteLines[$ni])</li>") }
            [void]$sb.Append('</ul></div>')
        }
    }
    # 番号と、Outlook での場所を、一覧と同じ名前の .ids ファイルに控える
    if ($hasNo) {
        $idsOut = $IdsPath
        if (-not $idsOut) { $idsOut = [IO.Path]::ChangeExtension($HtmlPath, '.ids') }
        try { [System.IO.File]::WriteAllLines($idsOut, $idLines.ToArray(), (New-Object System.Text.UTF8Encoding($false))) } catch { }
    }
    # 使い方（たたんでおく）
    [void]$sb.Append('<details class="help"><summary>操作方法（メールの開き方・絞り込み・検索・並べ替え）</summary><ul>')
    [void]$sb.Append('<li>上部の件数ボタンを押すと、該当する行のみ表示します。「すべて」で元に戻ります。</li>')
    [void]$sb.Append('<li>「人の処理」の列：担当者が処理済みのメールは「処理済み」、未処理のメールは「未処理」です（担当者の控えフォルダに同一メールが存在するかどうかで判定しています）。' + $(if ($HumanDoneCategories.Count -gt 0) { '「▲ 分類項目だけ」は、担当者が付ける分類項目はあるものの、控えフォルダにないメールです。' } else { '' }) + '</li>')
    [void]$sb.Append('<li>「検索」に文字を入力すると、該当する行のみ表示します（差出人・件名・ファイル名など）。</li>')
    [void]$sb.Append('<li>表の見出し（「受信日時」など）を押すと、その列で並べ替えます。再度押すと逆順になります。</li>')
    [void]$sb.Append('<li>長い文は 3 行までで省略しています。行を押すと、全文を表示します。</li>')
    [void]$sb.Append('<li>「詳細列を表示」を押すと、分類項目・フラグ・請求日などの列も表示します。</li>')
    if ($hasNo) {
        [void]$sb.Append('<li>番号または件名を押すと、該当メールが Outlook で開きます（ブラウザーに「開きますか」と表示された場合は「開く」を押してください）。開かない場合は、Outlook が起動しているかをご確認のうえ、「未処理チェック.bat」を再度実行してください。</li>')
        [void]$sb.Append('<li>メール内の、請求書を取得するリンクの URL は、同名の CSV の「リンクURL」列に記載しています。</li>')
    }
    [void]$sb.Append('</ul></details>')

    # いちばん上に出す、別の表（照合：「人はまだ・ツールは請求書と判断」「人は済み・ツールは自動で処理しない」など）
    #   1つめは $TopRows／$TopTitle／$TopCols。2つめからは $TopBoxes（Title・Lead・Kind・Rows・Cols・Fold を持つもの）
    $boxes = @()
    $topList = @($TopRows | ForEach-Object { $_ })
    if ($topList.Count -gt 0 -and @($TopCols).Count -gt 0) { $boxes += [pscustomobject]@{ Title = $TopTitle; Lead = ''; Kind = ''; Rows = $topList; Cols = @($TopCols); Fold = $false } }
    foreach ($tb in @($TopBoxes | ForEach-Object { $_ })) {
        if (-not $tb) { continue }
        $tbRows = @($tb.Rows | ForEach-Object { $_ })
        if ($tbRows.Count -eq 0 -or @($tb.Cols).Count -eq 0) { continue }
        $boxes += [pscustomobject]@{ Title = [string]$tb.Title; Lead = [string]$tb.Lead; Kind = [string]$tb.Kind; Rows = $tbRows; Cols = @($tb.Cols); Fold = [bool]$tb.Fold }
    }
    foreach ($bx in $boxes) {
        $bcls = 'topbox'
        if ($bx.Kind) { $bcls += ' ' + [string]$bx.Kind }
        [void]$sb.Append("<div class=""$bcls""><h2>$(ConvertTo-HtmlText $bx.Title)</h2>")
        if ($bx.Lead) { [void]$sb.Append("<p class=""lead"">$(ConvertTo-HtmlText $bx.Lead)</p>") }
        if ($bx.Fold) { [void]$sb.Append("<details><summary>一覧を表示（$($bx.Rows.Count) 件）</summary>") }
        [void]$sb.Append('<table><thead><tr>')
        if ($hasNo) { [void]$sb.Append('<th>番号</th>') }
        foreach ($c in $bx.Cols) { [void]$sb.Append("<th>$(ConvertTo-HtmlText $c)</th>") }
        [void]$sb.Append('</tr></thead><tbody>')
        foreach ($r in $bx.Rows) {
            [void]$sb.Append('<tr>')
            $href = Get-MailHref $r
            if ($hasNo) { [void]$sb.Append((Get-NoCell $r $noMap $href)) }
            foreach ($c in $bx.Cols) {
                $v = [string]$r.$c
                $td = ConvertTo-HtmlText $v
                if ($c -eq '件名' -and $href -and $v) { $td = "<a href=""$href"">$td</a>" }
                $cc = [string]$colClass[$c]
                if ($badgeCols -contains $c -and $v) {
                    [void]$sb.Append('<td class="bc">' + (Get-BadgeHtml $c $v) + '</td>')
                } else { [void]$sb.Append("<td class=""$cc"">$td</td>") }
            }
            [void]$sb.Append('</tr>')
        }
        [void]$sb.Append('</tbody></table>')
        if ($bx.Fold) { [void]$sb.Append('</details>') }
        [void]$sb.Append('</div>')
    }
    if ($boxes.Count -gt 0) { [void]$sb.Append('<h2>全件一覧</h2>') }

    # 絞り込み（判定・照合などの値ごとに、その行だけを表示する。スクリプトなしでも動くように、CSS で切り替える）
    #   いちばん大事な列（照合、なければ判定）は、数の大きなボタン。ほかの列は「ほかの条件」にたたむ
    $fGroups = @()
    $fi = 0
    $humShown = ($shown -contains '人の処理')
    foreach ($fc in @('確認', '保存', '照合', '判定', '人の処理', '採点', '優先度', 'フラグ', '分類項目', '控えの分類項目')) {
        if ($cols -notcontains $fc) { continue }
        if ($fc -eq '人の処理' -and -not $humShown) { continue }
        $vals = @($Rows | ForEach-Object { Get-FilterValue $_ $fc } | Group-Object | Sort-Object Count -Descending)
        if ($fc -eq '人の処理') { if ($vals.Count -lt 1) { continue } }
        elseif ($vals.Count -lt 2 -or $vals.Count -gt 14) { continue }
        if ($fc -eq '人の処理') { $vals = @($vals | Sort-Object @{ Expression = { if ([string]$_.Name -eq 'まだ') { 0 } elseif ([string]$_.Name -eq '分類項目だけ') { 1 } elseif ([string]$_.Name -eq '済み') { 2 } else { 3 } } }) }
        if ($fc -eq '照合' -or $fc -eq '判定' -or $fc -eq '保存' -or $fc -eq '確認') { $vals = @($vals | Sort-Object @{ Expression = { Get-ValueRank $fc ([string]$_.Name) } }, @{ Expression = { $_.Count }; Descending = $true }) }
        $map = @{}
        $vi = 0
        foreach ($g in $vals) { $map[[string]$g.Name] = $vi; $vi++ }
        $fGroups += [pscustomobject]@{ Col = $fc; Id = ('f' + $fi); Vals = $vals; Map = $map }
        $fi++
    }
    $total = @($Rows | ForEach-Object { $_ }).Count
    $css = New-Object System.Text.StringBuilder
    $inp = New-Object System.Text.StringBuilder
    $cards = New-Object System.Text.StringBuilder
    $pills = New-Object System.Text.StringBuilder
    $hum = New-Object System.Text.StringBuilder
    $on = '{background:#1c2330;color:#fff;border-color:#1c2330}'
    $cardOn = '{background:#1c2330;border-color:#1c2330;color:#fff}'
    $gi = 0
    foreach ($fg in $fGroups) {
        $all = [string]$fg.Id + 'a'
        $isHum = ($fg.Col -eq '人の処理')
        $isMain = ((-not $isHum) -and $gi -eq 0)
        if (-not $isHum) { $gi++ }
        [void]$inp.Append('<input class="fr" type="radio" name="' + $fg.Id + '" id="' + $all + '" checked>')
        if ($isHum) {
            [void]$css.Append('#' + $all + ':checked~.hum label[for=' + $all + ']' + $on)
            [void]$hum.Append('<b>担当者の処理状況</b><label class="seg" for="' + $all + '">すべて</label>')
            foreach ($g in $fg.Vals) {
                $id = [string]$fg.Id + 'v' + [string]$fg.Map[[string]$g.Name]
                $gname = [string]$g.Name
                $hk = Get-ValueKind '人の処理' $gname
                $label = $gname
                if ($gname -eq '済み') { $label = '✔ 処理済み' } elseif ($gname -eq 'まだ') { $label = '● 未処理' } elseif ($gname -eq '分類項目だけ') { $label = '▲ 分類項目だけ（控えにない）' }
                [void]$inp.Append('<input class="fr" type="radio" name="' + $fg.Id + '" id="' + $id + '">')
                [void]$css.Append('#' + $id + ':checked~table.main tr.r:not(.' + $id + '){display:none}')
                [void]$css.Append('#' + $id + ':checked~.hum label[for=' + $id + ']' + $on)
                [void]$hum.Append('<label class="seg ' + $hk + '" for="' + $id + '">' + (ConvertTo-HtmlText $label) + '<small>' + [string]$g.Count + ' 件</small></label>')
            }
            [void]$hum.Append('<span class="hint">「処理済み」＝担当者の控えフォルダに同一メールが存在。' + $(if ($HumanDoneCategories.Count -gt 0) { '「分類項目だけ」＝担当者が付ける分類項目はあるが、控えにない。' } else { '' }) + '上部の件数ボタンと組み合わせて絞り込めます。</span>')
            continue
        }
        if ($isMain) {
            [void]$css.Append('#' + $all + ':checked~.cards label[for=' + $all + ']' + $cardOn)
            [void]$css.Append('#' + $all + ':checked~.cards label[for=' + $all + '] .s,#' + $all + ':checked~.cards label[for=' + $all + '] small{color:#d5dae3}')
            [void]$cards.Append('<label class="card k-all" for="' + $all + '"><span class="n">' + [string]$total + '<small>件</small></span><span class="t">すべて</span><span class="s">' + (ConvertTo-HtmlText $fg.Col) + 'で絞り込まずに、全部を表示</span></label>')
        } else {
            [void]$css.Append('#' + $all + ':checked~.bar label[for=' + $all + ']' + $on)
            [void]$pills.Append('<div><b>' + (ConvertTo-HtmlText $fg.Col) + '</b><label class="pill" for="' + $all + '">すべて</label>')
        }
        foreach ($g in $fg.Vals) {
            $id = [string]$fg.Id + 'v' + [string]$fg.Map[[string]$g.Name]
            $gname = [string]$g.Name
            [void]$inp.Append('<input class="fr" type="radio" name="' + $fg.Id + '" id="' + $id + '">')
            [void]$css.Append('#' + $id + ':checked~table.main tr.r:not(.' + $id + '){display:none}')
            if ($isMain) {
                $kind = Get-ValueKind $fg.Col $gname
                if (-not $kind) { $kind = 'out' }
                $hint = Get-ValueHint $fg.Col $gname
                [void]$css.Append('#' + $id + ':checked~.cards label[for=' + $id + ']' + $cardOn)
                [void]$css.Append('#' + $id + ':checked~.cards label[for=' + $id + '] .s,#' + $id + ':checked~.cards label[for=' + $id + '] small{color:#d5dae3}')
                [void]$cards.Append('<label class="card k-' + $kind + '" for="' + $id + '"><span class="n">' + [string]$g.Count + '<small>件</small></span><span class="t">' + (ConvertTo-HtmlText (Get-ValueLabel $fg.Col $gname)) + '</span><span class="s">' + (ConvertTo-HtmlText $hint) + '</span></label>')
            } else {
                [void]$css.Append('#' + $id + ':checked~.bar label[for=' + $id + ']' + $on)
                [void]$pills.Append('<label class="pill" for="' + $id + '">' + (ConvertTo-HtmlText (Get-ValueLabel $fg.Col $gname)) + '（' + [string]$g.Count + '）</label>')
            }
        }
        if (-not $isMain) { [void]$pills.Append('</div>') }
    }
    if ($css.Length -gt 0) { [void]$sb.Append('<style>' + $css.ToString() + '</style>') }
    [void]$sb.Append($inp.ToString())
    if ($hasMore) { [void]$sb.Append('<input class="cb" type="checkbox" id="morecols">') }
    if ($cards.Length -gt 0) { [void]$sb.Append('<div class="cards">' + $cards.ToString() + '</div>') }
    if ($hum.Length -gt 0) { [void]$sb.Append('<div class="hum">' + $hum.ToString() + '</div>') }
    [void]$sb.Append('<div class="bar">')
    [void]$sb.Append('<span class="jsonly"><label for="q">検索</label><input id="q" type="search" placeholder="差出人・件名・ファイル名など" autocomplete="off"></span>')
    [void]$sb.Append('<span class="jsonly">表示 <b id="cnt"></b> 件</span>')
    if ($hasMore) { [void]$sb.Append('<label class="tog" for="morecols"><span class="off">詳細列を表示</span><span class="on">詳細列を非表示</span></label>') }
    [void]$sb.Append('<span class="jsonly"><button id="reset" type="button">絞り込みを解除</button></span>')
    if ($pills.Length -gt 0) { [void]$sb.Append('<details class="flt"><summary>その他の条件で絞り込む</summary>' + $pills.ToString() + '</details>') }
    [void]$sb.Append('</div>')

    # 一覧の表
    [void]$sb.Append('<table class="main"><thead><tr>')
    if ($hasNo) { [void]$sb.Append('<th class="no">番号</th>') }
    $moreStart = $false
    foreach ($c in $disp) {
        $x = ''
        if ($moreCols -contains $c) { $x = ' class="x"' }
        [void]$sb.Append("<th$x>$(ConvertTo-HtmlText $c)</th>")
    }
    [void]$sb.Append('</tr></thead><tbody>')
    foreach ($r in $Rows) {
        # 行の色（左の帯）：照合の一覧は「照合」、そのほかは「判定」で決める
        $kind = 'out'
        if ($r.確認) { $kind = Get-ValueKind '確認' ([string]$r.確認); if ($kind -eq 'err') { $kind = 'hot' } }
        elseif ($r.保存) { $kind = Get-ValueKind '保存' ([string]$r.保存) }
        elseif ($r.照合) {
            $kind = Get-ValueKind '照合' ([string]$r.照合)
            if ($r.照合 -like 'ツールだけ*' -and ([string]$r.優先度) -like '高*') { $kind = 'hot' }
            elseif ($r.照合 -like '一致*' -and $r.判定 -and [string]$r.判定 -ne '処理する') { $kind = Get-ValueKind '判定' ([string]$r.判定) }
        } elseif ($r.判定) { $kind = Get-ValueKind '判定' ([string]$r.判定) }
        if (-not $kind) { $kind = 'out' }
        $cls = 'r k-' + $kind
        foreach ($fg in $fGroups) { $cls += ' ' + [string]$fg.Id + 'v' + [string]$fg.Map[(Get-FilterValue $r $fg.Col)] }
        [void]$sb.Append("<tr class=""$cls"">")
        $href = Get-MailHref $r
        if ($hasNo) { [void]$sb.Append((Get-NoCell $r $noMap $href)) }
        foreach ($c in $disp) {
            $v = [string]$r.$c
            $td = ConvertTo-HtmlText $v
            $x = ''
            if ($moreCols -contains $c) { $x = ' x' }
            if ($badgeCols -contains $c) {
                if ($v) { [void]$sb.Append("<td class=""bc$x"">" + (Get-BadgeHtml $c $v) + '</td>') }
                else { [void]$sb.Append("<td class=""bc$x""></td>") }
                continue
            }
            if ($c -eq '件名' -and $href -and $v) { $td = "<a href=""$href"">$td</a>" }
            $cc = [string]$colClass[$c]
            [void]$sb.Append("<td class=""$cc$x""><div class=""c"">$td</div></td>")
        }
        [void]$sb.Append('</tr>')
    }
    [void]$sb.Append('</tbody></table>')
    [void]$sb.Append('<div id="none">該当する行がありません。「絞り込みを解除」を押すと、全件表示に戻ります。</div>')
    if ($jsHash) { [void]$sb.Append("`n<script>" + $js + "</script>`n") }
    [void]$sb.Append('</body></html>')
    [System.IO.File]::WriteAllText($HtmlPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
}

function New-Row {
    return [pscustomobject][ordered]@{
        判定 = ''; 理由 = ''; 受信日時 = ''; 差出人 = ''; 件名 = ''; 請求日 = ''; コピー先 = ''; 格納先 = ''; 添付ファイル = ''; 格納するファイル名 = ''; 結果 = ''
        フォルダ = ''; 照合 = ''; 採点 = ''; 分類項目 = ''; フラグ = ''; 人の処理 = ''
        EntryID = ''; StoreID = ''; MessageId = ''; CopyFolderName = ''; DestDir = ''; Files = @(); CopyExists = $false; Temps = @(); Listed = $true; LinkWeak = $false; SenderAdr = ''; 差出人の区分 = ''; Hashes = @(); 優先度 = ''; DateMiss = ''; DateSource = ''; TextWord = ''; ResendMark = $false; ResendSubject = $false; Replaces = @(); NoticeOnly = $false; BySubject = $false; 確認 = ''; 見立て = ''; 保存 = ''; 保存先のファイル = ''; AttInfo = @(); リンクURL = ''; 見出し = ''; 控えの分類項目 = ''; TitleState = ''
    }
}

function Test-MatchAny {
    param([string]$Text, [object[]]$Patterns)
    if ([string]::IsNullOrEmpty($Text) -or -not $Patterns) { return $false }
    foreach ($p in $Patterns) { if ($p -and $Text -match [string]$p) { return $true } }
    return $false
}

# 画像・飾りのファイルへのリンクか（メールの中のアイコンや、開封を調べるための画像など。請求書を受け取るリンクではない）
$AssetLinkExt = @('png', 'gif', 'jpg', 'jpeg', 'bmp', 'svg', 'webp', 'ico', 'css', 'js')
if ($null -ne $Flow.IgnoreLinkExtensions) { $AssetLinkExt = @($Flow.IgnoreLinkExtensions | Where-Object { $_ } | ForEach-Object { ([string]$_).TrimStart('.').ToLower() }) }
function Test-AssetUrl {
    param([string]$Url)
    if ([string]::IsNullOrEmpty($Url) -or $AssetLinkExt.Count -eq 0) { return $false }
    $u = ($Url -split '[?#]')[0]
    $m = [regex]::Match($u, '\.([A-Za-z0-9]{2,5})$')
    if (-not $m.Success) { return $false }
    return ($AssetLinkExt -contains ([string]$m.Groups[1].Value).ToLower())
}

# 本文のリンクのうち、請求書を受け取るためのものらしいリンク
function Get-InvoiceLinks {
    param([string]$Body, [string]$HtmlBody)
    $found = New-Object System.Collections.Generic.List[string]
    if ($Body) {
        foreach ($m in [regex]::Matches($Body, 'https?://[^\s"''<>()（）「」、。]+')) {
            $url = $m.Value.TrimEnd('.', ',', ')', '>')
            if (Test-MatchAny $url $Flow.IgnoreUrlPatterns) { continue }
            if (Test-AssetUrl $url) { continue }
            $start = [Math]::Max(0, $m.Index - [int]$Flow.LinkContextChars)
            $len   = [Math]::Min($Body.Length - $start, $m.Length + 2 * [int]$Flow.LinkContextChars)
            $ctx   = $Body.Substring($start, $len)
            if ((Test-MatchAny $url $Flow.LinkPatterns) -or (Test-ContainsAny $ctx $Flow.LinkContextKeywords)) {
                if (-not $found.Contains($url)) { $found.Add($url) }
            }
        }
    }
    if ($HtmlBody) {
        foreach ($m in [regex]::Matches($HtmlBody, '<a\s[^>]*href\s*=\s*["'']([^"'']+)["''][^>]*>(.*?)</a>', 'IgnoreCase, Singleline')) {
            $url  = [System.Net.WebUtility]::HtmlDecode($m.Groups[1].Value)
            $text = ($m.Groups[2].Value -replace '<[^>]+>', '')
            if ($url -notmatch '^https?://') { continue }
            if (Test-MatchAny $url $Flow.IgnoreUrlPatterns) { continue }
            if (Test-AssetUrl $url) { continue }
            if ((Test-MatchAny $url $Flow.LinkPatterns) -or (Test-ContainsAny $text $Flow.LinkContextKeywords) -or (Test-ContainsAny $text $Flow.Keyword2)) {
                if (-not $found.Contains($url)) { $found.Add($url) }
            }
        }
    }
    return $found.ToArray()
}

# ---------------------------------------------------------------------------
# 業者一覧（Excel）：ファイル名に付ける会社名を、一覧の正しい表記にそろえる
# ---------------------------------------------------------------------------
function Get-AddrDomain {
    param([string]$Addr)
    if ($Addr -match '@([^@>\s]+)\s*>?\s*$') { return $Matches[1].ToLower().Trim().TrimEnd('.') }
    return ''
}
function Get-BaseDomain {
    param([string]$HostName)
    $p = @($HostName.ToLower().TrimEnd('.') -split '\.' | Where-Object { $_ })
    if ($p.Count -ge 3 -and $p[-1] -eq 'jp' -and @('co', 'ne', 'or', 'ac', 'go', 'ed', 'gr', 'lg', 'ad') -contains $p[-2]) { return ($p[-3..-1] -join '.') }
    if ($p.Count -ge 2) { return ($p[-2..-1] -join '.') }
    return $HostName.ToLower()
}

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
            $list.Add([pscustomobject]@{ Name = $name; Norm = (ConvertTo-MatchText $name); Core = (Get-CompanyCore (ConvertTo-MatchText $name)); Mails = $mails; Domains = $doms })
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

function Get-EditDistance {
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
# 会社名（株式会社などを除いた部分）が、ほぼ同じか。文字認識の1〜2文字の読み違いを同じとみなす
function Test-SimilarName {
    param([string]$A, [string]$B)
    if (-not $A -or -not $B) { return $false }
    if ($A -eq $B) { return $true }
    if ([Math]::Min($A.Length, $B.Length) -ge 4 -and ($A.Contains($B) -or $B.Contains($A))) { return $true }
    $d = Get-EditDistance $A $B
    $max = [Math]::Max($A.Length, $B.Length)
    return (($max -ge 4 -and $d -le 1) -or ($max -ge 8 -and $d -le 2))
}
# 差出人のアドレスから、業者一覧の業者を探す（アドレスが一致、または共用でないドメインが一致）
function Find-VendorBySender {
    param([string]$SenderAdr)
    $adr = ([string]$SenderAdr).ToLower().Trim()
    if (-not $adr) { return $null }
    $list = Get-VendorList
    foreach ($v in $list) { if ($v.Mails -contains $adr) { return $v } }
    $bd = Get-BaseDomain (Get-AddrDomain $adr)
    if ($bd -and (@($Config.VendorList.SharedDomains) -notcontains $bd) -and $script:VendorDomainNames.ContainsKey($bd) -and $script:VendorDomainNames[$bd].Count -eq 1) {
        $nm = @($script:VendorDomainNames[$bd].Values)[0]
        foreach ($v in $list) { if ($v.Name -eq $nm) { return $v } }
    }
    return $null
}
# ファイル名に付ける会社名を決める
#   1) 請求書の中に、業者一覧の会社名がそのまま出てくる → 一覧の表記
#   2) 読み取った会社名が、業者一覧の会社名とほぼ同じ → 一覧の表記（読み違いの修正）
#   3) 読み取った会社名（業者一覧にない会社）→ 読み取ったまま
#   4) 読み取れないが、差出人が業者一覧にある → 一覧の表記
function Resolve-VendorName {
    param([string]$OcrName, [string]$Text, [string]$SenderAdr)
    $script:VendorHow = ''
    $list = Get-VendorList
    if ($list.Count -eq 0) { if ($OcrName) { $script:VendorHow = 'ocr' }; return $OcrName }
    $t = ConvertTo-MatchText $Text
    $ocrCore = ''
    if ($OcrName) { $ocrCore = Get-CompanyCore (ConvertTo-MatchText $OcrName) }
    $sv = Find-VendorBySender $SenderAdr
    $hits = @()
    if ($t) {
        foreach ($v in $list) {
            if (-not $v.Core) { continue }
            $key = ''
            if ($v.Core.Length -ge 4) { $key = [string]$v.Core }
            elseif ($v.Norm.Length -ge 4 -and $v.Norm -ne $v.Core) { $key = [string]$v.Norm }   # 短い名前は「株式会社」なども含めて一致するときだけ
            if (-not $key) { continue }
            $pos = $t.IndexOf($key, [StringComparison]::OrdinalIgnoreCase)
            # 「〇〇(株)工場新築工事」のように、工事の名前の一部として出てくるところは数えない
            while ($pos -ge 0) {
                $rest = ($t.Substring($pos + $key.Length)) -replace ('^(?:' + $CorpForm + ')'), ''
                if ($rest -notmatch $ProjectAfterFlat) { break }
                if (($pos + 1) -ge $t.Length) { $pos = -1; break }
                $pos = $t.IndexOf($key, $pos + 1, [StringComparison]::OrdinalIgnoreCase)
            }
            if ($pos -ge 0) { $hits += [pscustomobject]@{ Pos = $pos; V = $v } }
        }
    }
    if ($hits.Count -gt 0) {
        $script:VendorHow = 'text'
        $hits = @($hits | Sort-Object Pos)
        if ($ocrCore) { foreach ($h in $hits) { if (Test-SimilarName $ocrCore $h.V.Core) { return [string]$h.V.Name } } }
        if ($sv) { foreach ($h in $hits) { if ($h.V.Name -eq $sv.Name) { return [string]$h.V.Name } } }
        return [string]$hits[0].V.Name
    }
    if ($ocrCore) {
        foreach ($v in $list) { if ($v.Core -and (Test-SimilarName $ocrCore $v.Core)) { $script:VendorHow = 'similar'; return [string]$v.Name } }
        $script:VendorHow = 'ocr'
        return $OcrName
    }
    if ($sv) { $script:VendorHow = 'sender'; return [string]$sv.Name }
    return ''
}

# ---------------------------------------------------------------------------
# 添付の判定・読み取り結果の記録・リンクの判定
# ---------------------------------------------------------------------------
# 文字認識した結果は、ファイルの中身ごとに記録して、次からは読み直さない
#   置き場所：このパソコンの決まった場所（%LOCALAPPDATA%\請求メール処理\ocr_cache）。ツールを別のフォルダに展開し直しても、読み直さずにすむ
#   config.json の "Cache": { "Folder": "..." } で変えられる。作れないときは、これまでどおり system\ocr_cache
$CacheDirOld = Join-Path $ScriptDir 'ocr_cache'
$CacheDir = ''
try {
    $cacheSet = ''
    if ($null -ne $Config.Cache -and $Config.Cache.Folder) { $cacheSet = [string]$Config.Cache.Folder }
    if ($cacheSet) {
        $cacheSet = [Environment]::ExpandEnvironmentVariables($cacheSet)
        if (-not [IO.Path]::IsPathRooted($cacheSet)) { $cacheSet = Join-Path $ScriptDir $cacheSet }
        $CacheDir = $cacheSet
    } else {
        $cacheBase = [Environment]::GetFolderPath('LocalApplicationData')
        if ($cacheBase) { $CacheDir = Join-Path (Join-Path $cacheBase '請求メール処理') 'ocr_cache' }
    }
    if ($CacheDir -and -not (Test-Path -LiteralPath $CacheDir)) { New-Item -ItemType Directory -Path $CacheDir -Force | Out-Null }
} catch { $CacheDir = '' }
if (-not $CacheDir -or -not (Test-Path -LiteralPath $CacheDir)) {
    $CacheDir = $CacheDirOld
    if (-not (Test-Path -LiteralPath $CacheDir)) { New-Item -ItemType Directory -Path $CacheDir -Force | Out-Null }
}
# 前の置き場所（system\ocr_cache）に記録が残っていれば、新しい置き場所へ写す（まだないものだけ。元は消さない）
$script:CacheMoved = 0
if ($CacheDir -ne $CacheDirOld -and (Test-Path -LiteralPath $CacheDirOld -PathType Container)) {
    try {
        foreach ($cfOld in (Get-ChildItem -LiteralPath $CacheDirOld -File -Filter '*.txt' -ErrorAction SilentlyContinue)) {
            $cfNew = Join-Path $CacheDir $cfOld.Name
            if (-not (Test-Path -LiteralPath $cfNew)) { Copy-Item -LiteralPath $cfOld.FullName -Destination $cfNew -ErrorAction SilentlyContinue; $script:CacheMoved++ }
        }
    } catch { }
}
$script:OcrCount   = 0
$script:OcrMissing = $false
function Get-AttachmentText {
    param([string]$Path, [string]$Kind)
    $hash = Get-FileSha256 $Path
    $cf = Join-Path $CacheDir ($hash + '.txt')
    if (Test-Path -LiteralPath $cf) { return [string][IO.File]::ReadAllText($cf, [Text.Encoding]::UTF8) }
    if (-not (Initialize-Ocr)) { $script:OcrMissing = $true; return $null }
    $text = ''
    $script:PageTitles = @()
    try { $text = [string](Get-OcrText $Path $Kind) } catch { $text = '' }   # 読めないファイル（パスワード付きPDFなど）は空として記録
    try { [IO.File]::WriteAllText($cf, $text, (New-Object System.Text.UTF8Encoding($false))) } catch { }
    # 大きな見出しも、いっしょに記録する（ページごとに1行）
    if ($UseTitle) { try { [IO.File]::WriteAllText((Join-Path $CacheDir ($hash + '.titles.txt')), (@($script:PageTitles) -join "`n"), (New-Object System.Text.UTF8Encoding($false))) } catch { } }
    $script:OcrCount++
    if (($script:OcrCount % 20) -eq 0) { Write-Host "  添付を文字認識中... $($script:OcrCount) 件（一度読んだ添付は、次回から読み直しません）" }
    return $text
}

# 添付の「大きな見出し」（ページごとに1行。見つからないページは空行）。記録がなければ、1回だけ読み直して記録する
function Get-AttachmentTitles {
    param([string]$Path, [string]$Kind)
    if (-not $UseTitle) { return '' }
    $hash = Get-FileSha256 $Path
    $tfile = Join-Path $CacheDir ($hash + '.titles.txt')
    if (Test-Path -LiteralPath $tfile) { return [string][IO.File]::ReadAllText($tfile, [Text.Encoding]::UTF8) }
    if (-not (Initialize-Ocr)) { return '' }
    $script:PageTitles = @()
    try { [void](Get-OcrText $Path $Kind) } catch { }
    $joined = (@($script:PageTitles) -join "`n")
    try { [IO.File]::WriteAllText($tfile, $joined, (New-Object System.Text.UTF8Encoding($false))) } catch { }
    $script:TitleCount++
    if (($script:TitleCount % 20) -eq 0) { Write-Host "  見出しを確認中... $($script:TitleCount) 件（前に読んだ添付を、1回だけ読み直しています。次回からは読み直しません）" }
    return $joined
}

# 添付1つの判定
#   strong … 請求書と判断（書類の種類の言葉のうち最初に出てくるのが「請求書」／「請求」＋登録番号・金額などの記載）
#   weak   … 「請求」に関係しそうだが、請求書とは言い切れない
#   none   … 関係なさそう
function Get-DocClass {
    param([string]$Text, [string]$FileName)
    $res = [pscustomobject]@{ Level = 'none'; Why = '' }
    $t  = ConvertTo-MatchText $Text
    $fn = ConvertTo-MatchText $FileName
    $strongWords = @($Flow.Keyword2 | ForEach-Object { ConvertTo-MatchText ([string]$_) } | Where-Object { $_ })
    $weakWords   = @($Flow.Keyword1 | ForEach-Object { ConvertTo-MatchText ([string]$_) } | Where-Object { $_ })
    $otherTypes  = @($Flow.OtherDocTypes | ForEach-Object { ConvertTo-MatchText ([string]$_) } | Where-Object { $_ })

    # 書類の種類を表す言葉のうち、いちばん先に出てくるもの（＝書類の題名とみなす）
    $first = ''; $firstPos = [int]::MaxValue; $strongPos = -1
    foreach ($w in $strongWords) {
        $p = $t.IndexOf($w, [StringComparison]::OrdinalIgnoreCase)
        if ($p -ge 0) {
            if ($strongPos -lt 0 -or $p -lt $strongPos) { $strongPos = $p }
            if ($p -lt $firstPos) { $first = $w; $firstPos = $p }
        }
    }
    $firstIsStrong = [bool]$first
    foreach ($w in $otherTypes) {
        $p = $t.IndexOf($w, [StringComparison]::OrdinalIgnoreCase)
        # 「注文書番号」「契約書No」のように、ほかの書類の番号を書いただけのものは、題名とみなさない
        while ($p -ge 0) {
            $rest = $t.Substring($p + $w.Length, [Math]::Min(5, $t.Length - $p - $w.Length))
            if ($rest -match '^(?:番号|の番号|no|№|ナンバー)') { $p = $t.IndexOf($w, $p + 1, [StringComparison]::OrdinalIgnoreCase) } else { break }
        }
        if ($p -ge 0 -and $p -lt $firstPos) { $first = $w; $firstPos = $p; $firstIsStrong = $false }
    }
    $hasWeak = Test-ContainsAny $t $weakWords
    $evidence = ($t -match 'T\d{13}') -or (Test-ContainsAny $t @($Flow.EvidenceWords | ForEach-Object { ConvertTo-MatchText ([string]$_) }))

    if ($first -and $firstIsStrong) { $res.Level = 'strong'; $res.Why = "添付の中に「$first」" }
    elseif ($first -and $strongPos -ge 0 -and ($strongPos - $firstPos) -le ($first.Length + 3)) { $res.Level = 'strong'; $res.Why = "添付は「$first」と請求書を兼ねた書類" }
    elseif ($first -and $strongPos -ge 0) { $res.Level = 'weak'; $res.Why = "添付は「$first」のようだが、請求書の文字もある" }
    elseif (-not $first -and $hasWeak -and $evidence) { $res.Level = 'strong'; $res.Why = '添付の中に「請求」と、登録番号・金額などの記載' }
    elseif ($hasWeak) { $res.Level = 'weak'; $res.Why = '添付の中に「請求」' }
    elseif (Test-ContainsAny $fn $weakWords) { $res.Level = 'weak'; $res.Why = 'ファイル名に「請求」' }

    # ファイル名で補う
    $fnOther = Get-OtherDocWord $FileName
    if ($fnOther) {
        # ファイル名が「見積書」「注文請書」などで「請求」が入っていない → 請求書としては扱わない
        #   中に「請求書」の文字があるものだけ、念のため確認に回す（注文請書の決まり文句に「請求書」とあることが多い）
        if ($strongPos -ge 0) { $res.Level = 'weak'; $res.Why = "ファイル名は「$fnOther」だが、添付の中に「請求書」の文字もある" }
        else { $res.Level = 'none'; $res.Why = '' }
    }
    elseif ($res.Level -ne 'strong' -and (Test-ContainsAny $fn $strongWords)) {
        # ファイル名に「請求書」とある → 請求書と判断（中の文字が「注文書番号」などで紛らわしい・読み取れない場合の補い）
        $res.Level = 'strong'
        if ($strongPos -ge 0) { $res.Why = 'ファイル名と添付の中に「請求書」' } else { $res.Why = 'ファイル名に「請求書」（添付の中からは読み取れず）' }
    }
    return $res
}

# 自社が発行した請求書らしいか：自社名が載っているが宛名（御中・様）ではなく、ほかの会社が宛名になっている
function Test-OwnIssued {
    param([string]$Text)
    if ($OwnCores.Count -eq 0) { return $false }
    $t = ConvertTo-MatchText $Text
    if (-not $t) { return $false }
    $found = $false
    foreach ($o in $OwnCores) {
        $i = $t.IndexOf($o, [StringComparison]::OrdinalIgnoreCase)
        while ($i -ge 0) {
            $found = $true
            $start = $i + $o.Length
            $after = $t.Substring($start, [Math]::Min(12, $t.Length - $start))
            if ($after -match '御中|様|殿') { return $false }   # 自社が宛名 ＝ 自社あての請求書
            $i = $t.IndexOf($o, $i + 1, [StringComparison]::OrdinalIgnoreCase)
        }
    }
    if (-not $found) { return $false }
    $pat = '(?:(?:' + $CorpForm + ')[^\s、。,:;()]{1,20}?|[^\s、。,:;()]{1,20}?(?:' + $CorpForm + '))(?:御中|様)'
    foreach ($m in [regex]::Matches($t, $pat)) {
        $isOwn = $false
        foreach ($o in $OwnCores) { if ($m.Value.IndexOf($o, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $isOwn = $true } }
        if (-not $isOwn) { return $true }
    }
    return $false
}

# リンクが請求書を受け取るためのものと言えるか：請求書サービスのURL、またはリンクの近く（前後80文字）に「請求」がある
function Test-StrongLink {
    param([string]$Url, [string]$Body, [string]$HtmlBody)
    if (Test-MatchAny $Url $StrongLinkPatterns) { return $true }
    $n = [int]$Flow.LinkContextChars
    $i = ([string]$Body).IndexOf($Url, [StringComparison]::OrdinalIgnoreCase)
    if ($i -ge 0) {
        $from = [Math]::Max(0, $i - $n)
        $ctx = $Body.Substring($from, [Math]::Min($Body.Length - $from, $Url.Length + 2 * $n))
        return (Test-ContainsAny $ctx $Flow.Keyword1)
    }
    $j = ([string]$HtmlBody).IndexOf($Url, [StringComparison]::OrdinalIgnoreCase)
    if ($j -lt 0) { $Url = $Url.Replace('&', '&amp;'); $j = ([string]$HtmlBody).IndexOf($Url, [StringComparison]::OrdinalIgnoreCase) }
    if ($j -ge 0) {
        $from = [Math]::Max(0, $j - 300)
        $ctx = ($HtmlBody.Substring($from, [Math]::Min($HtmlBody.Length - $from, $Url.Length + 600)) -replace '<[^>]+>', ' ')
        return (Test-ContainsAny $ctx $Flow.Keyword1)
    }
    return $false
}

function Get-FlagText {
    param($Mail)
    $st = 0
    try { $st = [int]$Mail.FlagStatus } catch { }
    if ($st -eq 1) { return '完了' }
    if ($st -eq 2) { return '旗あり' }
    return 'なし'
}

# 1通のメールを判定して、一覧の1行を返す。$CheckMode（答え合わせ）のときは、処理済みのしるしでは飛ばさない
function Get-MailJudgement {
    param($Mail, [datetime]$Received, [string]$MailStore, [bool]$CheckMode)
    $row = New-Row
    $row.受信日時 = $Received.ToString('yyyy/MM/dd HH:mm')
    $row.差出人   = [string]$Mail.SenderName
    $subject = [string]$Mail.Subject
    $body    = [string]$Mail.Body
    $row.件名     = $subject
    $row.EntryID  = [string]$Mail.EntryID
    $row.StoreID  = $MailStore
    $htmlBody = ''
    try { $htmlBody = [string]$Mail.HTMLBody } catch { }
    $senderAdr = ''
    try { $senderAdr = Get-SenderSmtp $Mail } catch { }
    $row.SenderAdr = ([string]$senderAdr).ToLower().Trim()
    $textHasWeak   = Test-ContainsAny "$subject`n$body" $Flow.Keyword1
    $textHasStrong = Test-ContainsAny "$subject`n$body" $Flow.Keyword2
    $orderSubject = ''
    try { $orderSubject = [string](Get-OrderSubjectWord $subject) } catch { $orderSubject = '' }
    if ($textHasWeak) { $row.TextWord = 'あり' } else { $row.TextWord = 'なし' }
    # 「再送」「訂正」などの言葉（件名、または本文のはじめ）。再送・訂正版への差し替えの判断に使う
    try {
        $resendHead = [string]$body
        if ($resendHead.Length -gt 300) { $resendHead = $resendHead.Substring(0, 300) }
        $row.ResendSubject = [bool](Test-ResendMark $subject)
        $row.ResendMark = ($row.ResendSubject -or [bool](Test-ResendMark $resendHead))
    } catch { }

    # --- 飛ばすもの ---
    $cats = @(Get-CategoryList ([string]$Mail.Categories))
    $row.分類項目 = ($cats -join ', ')
    $row.フラグ = Get-FlagText $Mail
    $row.MessageId = Get-MessageId $Mail
    try {
        $lbSubj = [string]$Mail.Subject
        if ($lbSubj.Length -gt 30) { $lbSubj = $lbSubj.Substring(0, 30) + '…' }
        $script:NowMailLabel = ([datetime]$Mail.ReceivedTime).ToString('yyyy/MM/dd HH:mm') + ' ' + [string]$Mail.SenderName + '「' + $lbSubj + '」'
    } catch { $script:NowMailLabel = '' }
    $script:NowAttName = ''
    if (-not $CheckMode) {
        if ($markCategory -and $markOriginal -and ($cats -contains $markCategory)) {
            $row.判定 = '処理済み'; $row.理由 = "前に処理したメール（分類「$markCategory」あり）"; return $row
        }
        if (-not $markOriginal -and $copied.ContainsKey($row.MessageId)) {
            $row.判定 = '処理済み'; $row.理由 = "前に処理したメール（コピー先の「$($copied[$row.MessageId])」にコピーあり）"; return $row
        }
        $skipCat = @($cats | Where-Object { @($Olk.SkipCategories) -contains $_ }) | Select-Object -First 1
        if ($skipCat) {
            $row.判定 = 'スキップ'; $row.理由 = "分類「$skipCat」あり"; $row.Listed = $textHasWeak; return $row
        }
    }

    # --- 添付を集める（PDF・画像・ZIP の中の PDF・画像） ---
    $attObjs = @(); $zipNotes = @()
    foreach ($att in $Mail.Attachments) {
        try {
            if ($att.Type -ne 1) { continue }
            $name = [string]$att.FileName
            $script:NowAttName = $name
            $ext  = [IO.Path]::GetExtension($name).ToLower()
            $kind = ''
            if ($ext -eq '.pdf') { $kind = 'PDF' }
            elseif ($ImageExts -contains $ext) {
                if ([double]$att.Size -lt [double]$Flow.MinImageBytes) { continue }   # 署名のロゴなど
                if (Test-InlineAttachment $att $htmlBody) { continue }               # 本文に埋め込まれた画像
                $kind = '画像'
            }
            elseif ($ext -eq '.zip') {
                if ([double]$att.Size -gt [double]$Flow.MaxZipMB * 1MB) { $zipNotes += "$name（大きすぎるため未確認）"; continue }
                $ztmp = Join-Path $TempDir ([Guid]::NewGuid().ToString('N') + '.zip')
                $att.SaveAsFile($ztmp)
                $zr = Expand-ZipAttachment $ztmp $name
                Remove-Item -LiteralPath $ztmp -Force -ErrorAction SilentlyContinue
                if ($zr.Encrypted) { $zipNotes += "$name（パスワード付き）" }
                elseif ($zr.Error) { $zipNotes += "$name（開けませんでした）" }
                else { foreach ($zf in @($zr.Files)) { $zf | Add-Member -NotePropertyName Level -NotePropertyValue 'none'; $zf | Add-Member -NotePropertyName Why -NotePropertyValue ''; $attObjs += $zf } }
                continue
            }
            else { continue }
            $tmp = Join-Path $TempDir ([Guid]::NewGuid().ToString('N') + '_' + (Get-SafeFileName $name))
            $att.SaveAsFile($tmp)
            $attObjs += [pscustomobject]@{ Att = $null; Name = $name; Kind = $kind; Temp = $tmp; Size = [double]$att.Size; From = ''; HasWord = $false; Date = $null; Company = ''; CompanyFrom = ''; CompanyWeak = $false; CompanyAlt = ''; CompanyAltFrom = ''; Content = ''; Level = 'none'; Why = ''; DateMiss = ''; MonthDate = $null; MonthSource = '' }
        }
        finally { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($att) } catch { } }
    }
    $row.添付ファイル = (@(@($attObjs | ForEach-Object { if ($_.From) { "$($_.Name)（$($_.From) の中）" } else { $_.Name } }) + $zipNotes) -join ' / ')
    $row.Temps = @($attObjs | ForEach-Object { $_.Temp })

    # --- スキップする言葉（添付のファイル名も見る） ---
    $skipWord = ''
    foreach ($w in @($Flow.SkipKeywords)) {
        if ($w -and ("$subject`n$body`n$($row.添付ファイル)").IndexOf([string]$w, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $skipWord = [string]$w; break }
    }
    if ($skipWord) {
        $row.判定 = 'スキップ'; $row.理由 = "「$skipWord」のメールのため"; $row.Listed = ($CheckMode -or $textHasWeak); return $row
    }

    # --- 中を確認できない ZIP があるメールは、自動では処理しない ---
    if ($zipNotes.Count -gt 0) {
        # 件名・本文・ファイル名に「請求」があるメールだけ「手作業で確認」にする（関係のないパスワード付きZIPは対象外）
        $related = ($textHasWeak -or (Test-ContainsAny ([string]$row.添付ファイル) $Flow.Keyword1))
        if ($related) { $row.判定 = '手作業で確認'; $row.理由 = 'ZIPの中を確認できません：' + ($zipNotes -join '、') }
        else { $row.判定 = '対象外'; $row.理由 = 'ZIPの中を確認できず、件名・本文・ファイル名に「請求」もない：' + ($zipNotes -join '、'); $row.Listed = $CheckMode }
        return $row
    }

    # --- 添付の入口：添付の中身で判断 ---
    if ($attObjs.Count -gt 0) {
        $read = 0
        $readChars = 0
        $rotateNote = ''
        $otherNamed = 0
        $ownIssued = $false
        $mailNames = $null
        $titleNotes = @()
        $titleInv = @{}     # 大きな見出しが「請求書」だった添付（一時ファイルの場所 → 見出しの文字）
        $titleOther = @{}   # 大きな見出しが、ほかの書類（注文請書など）だった添付
        foreach ($a in $attObjs) {
            if ($CheckMode) {
                # 照合用：同じ添付かどうかを見分ける指紋。保存もれの確認用に、大きさも控える
                try {
                    $ah = [string](Get-FileSha256 $a.Temp)
                    $row.Hashes += $ah
                    $row.AttInfo += [pscustomobject]@{ Name = [string]$a.Name; Hash = $ah; Size = [long](Get-Item -LiteralPath $a.Temp).Length; Temp = [string]$a.Temp }
                } catch { }
            }
            $text = $null
            if ($read -lt [int]$Flow.MaxAttachmentsToRead -and [double]$a.Size -le [double]$Flow.MaxFileMB * 1MB) {
                $read++
                $text = Get-AttachmentText $a.Temp $a.Kind
                # ほとんど読み取れない添付（横向き・逆さまのスキャンなど）は、向きを変えて読み直す（件名・本文に「請求」があるメールだけ）
                if ($textHasWeak -and $null -ne $text -and -not (Test-ContainsAny ([string]$text) $Flow.Keyword1)) {
                    $baseLen = (ConvertTo-MatchText ([string]$text)).Length
                    if ($baseLen -lt $RotateMaxChars) {
                        try { $rt = [string](Get-RotatedText ([string]$a.Temp) ([string]$a.Kind) $baseLen); if ($rt) { $text = $rt } elseif ($script:RotateInfo) { $rotateNote = '、' + $script:RotateInfo } } catch { }
                    }
                }
            }
            if ($text) { $readChars += (ConvertTo-MatchText ([string]$text)).Length }
            if (Get-OtherDocWord ([string]$a.Name)) { $otherNamed++ }
            $c = Get-DocClass ([string]$text) $a.Name
            $a.Level = $c.Level; $a.Why = $c.Why
            # 注文書のやりとりのメールで、ファイル名が番号だけの添付：注文請書のことが多いので、自動では処理しない
            if ($a.Level -eq 'strong' -and $orderSubject -and (Test-NumberOnlyName ([string]$a.Name))) {
                $a.Level = 'weak'; $a.Why = "件名が「$orderSubject」のメールで、ファイル名が番号だけの添付（注文請書のことが多いため、自動では処理しません）"
            }
            # 大きな見出しで確かめる（「請求」の文字がある添付だけ）：見出しが「請求書」なら、請求書と判断する
            if ($UseTitle -and $text -and (Test-ContainsAny ([string]$text) $Flow.Keyword1)) {
                try {
                    $ttl = ''; $ttlKind = ''
                    foreach ($pl in @(([string](Get-AttachmentTitles ([string]$a.Temp) ([string]$a.Kind))) -split "`n")) {
                        $tl = Get-PageTitle ([string]$pl)
                        $tk = Get-TitleType ([string]$tl)
                        if (-not $tk.Kind) { continue }
                        if (-not $ttl) { $ttl = [string]$tl; $ttlKind = [string]$tk.Kind }
                        if ($tk.Kind -eq 'invoice') { $ttl = [string]$tl; $ttlKind = 'invoice'; break }
                    }
                    if ($ttl) {
                        $titleNotes += ([string]$a.Name + '：「' + $ttl + '」')
                        if ($ttlKind -eq 'invoice') { $titleInv[[string]$a.Temp] = [string]$ttl }
                        if ($ttlKind -eq 'invoice' -and $a.Level -ne 'strong') { $a.Level = 'strong'; $a.Why = "いちばん上の大きな見出しが「$ttl」" }
                        if ($ttlKind -eq 'other') {
                            # 見出しが、注文書・注文請書・見積書など：請求書としては扱わず、確認に回す
                            $titleOther[[string]$a.Temp] = [string]$ttl
                            if ($TitleOtherToCheck -and $a.Level -eq 'strong') { $a.Level = 'weak'; $a.Why = "いちばん上の大きな見出しが「$ttl」（請求書ではない書類のようです）" }
                        }
                    } else { $titleNotes += ([string]$a.Name + '：（見つからず）') }
                } catch { }
            }
            # 設定で「大きな見出しの請求書だけを処理する」にしているとき：見出しを読み取れない添付は、確認に回す
            if ($RequireInvoiceTitle -and $a.Level -eq 'strong' -and -not $titleInv.ContainsKey([string]$a.Temp)) {
                $a.Level = 'weak'; $a.Why = '大きな見出しの「請求書」を読み取れない（' + [string]$a.Why + '）'
            }
            if ($text) {
                # 自社が出した請求書（控えなど）は、自動では処理せず確認に回す
                if ($a.Level -eq 'strong' -and (Test-OwnIssued $text)) { $a.Level = 'weak'; $a.Why = '自社が発行した請求書の可能性（宛名が自社ではなく、ほかの会社）'; $ownIssued = $true }
                try { $a.Date = Find-InvoiceDate $text $Received } catch { }
                if (-not $a.Date) {
                    try { $a.MonthDate = Find-InvoiceMonth $text $Received; $a.MonthSource = [string]$script:LastMonthSource } catch { }
                    if (-not $a.MonthDate) { try { $a.MonthDate = Find-YearlessDate $text $Received; if ($a.MonthDate) { $a.MonthSource = '月日のみ（年なし）' } } catch { } }
                    if ($CheckMode -and -not $a.MonthDate) { try { $a.DateMiss = Get-DateMissReason $text $Received } catch { } }
                }
                try { $a.Content = Find-ContentName $text } catch { }
            }
            # 会社名：請求書の文字 → 業者一覧・メール（差出人の名前・本文・件名）で確かめる → 請求書と判断した添付は、ハンコの色を消して読み直す
            if ($null -eq $mailNames) { try { $mailNames = @(Get-MailCompanyNames ([string]$Mail.SenderName) $body $subject) } catch { $mailNames = @() } }
            try { $a.Company = Resolve-Company ([string]$text) $senderAdr $mailNames ([string]$a.Temp) ([string]$a.Kind) ($a.Level -eq 'strong'); $a.CompanyFrom = [string]$script:CompanyFrom; $a.CompanyWeak = [bool]$script:CompanyWeak; $a.CompanyAlt = [string]$script:CompanyAlt; $a.CompanyAltFrom = [string]$script:CompanyAltFrom } catch { }
        }
        $row.見出し = ($titleNotes -join ' / ')
        if ($titleInv.Count -gt 0) { $row.TitleState = '請求書' } elseif ($titleOther.Count -gt 0) { $row.TitleState = 'ほかの書類' } elseif ($titleNotes.Count -gt 0) { $row.TitleState = '見つからず' }
        $strong = @($attObjs | Where-Object { $_.Level -eq 'strong' })
        $weak   = @($attObjs | Where-Object { $_.Level -eq 'weak' })
        if ($strong.Count -gt 0) {
            $row.判定 = '処理する'; $row.理由 = "$($strong[0].Why)（$($strong[0].Name)）"
            if (-not $textHasWeak) {
                # 件名・本文に「請求」がないメールは、添付が請求書に見えても自動では処理しない（人が見て判断する）。
                # ただし、添付のいちばん上に大きく「請求書」と書いてあるものは、請求書とみて処理する
                $bigTitle = $null
                if ($TitleAllowsNoTextWord) { $bigTitle = @($strong | Where-Object { $titleInv.ContainsKey([string]$_.Temp) }) | Select-Object -First 1 }
                if ($bigTitle) { $row.理由 = "いちばん上の大きな見出しが「$($titleInv[[string]$bigTitle.Temp])」（$($bigTitle.Name)）。件名・本文に「請求」はないが、大きな見出しで請求書と判断" }
                elseif ($RequireTextWord) { $row.判定 = '要確認'; $row.理由 += '。件名・本文に「請求」がないため、自動では処理しません' }
                else { $row.理由 += '。件名・本文に「請求」はなし' }
            }
        }
        elseif ($weak.Count -gt 0) {
            $row.判定 = '要確認'
            if ($ownIssued) { $row.理由 = "$($weak[0].Why)（$($weak[0].Name)）。受け取った請求書かどうか確認してください" }
            else { $row.理由 = "$($weak[0].Why)（$($weak[0].Name)）。請求書かどうか確認してください" }
        }
        elseif ($textHasStrong -and $otherNamed -lt $attObjs.Count) {
            # （添付がすべて「見積書」「契約書」などの名前のときは、ここでは確認に回さない）
            $row.判定 = '要確認'
            if ($script:OcrMissing) { $row.理由 = '件名・本文に「請求書」とあるが、文字認識が使えず添付を確認できない' }
            else {
                $row.理由 = '件名・本文に「請求書」とあるが、添付からは読み取れない（添付から読み取れた文字：' + $readChars + ' 文字' + $rotateNote + '）'
                # 件名に「請求書」があり、添付が PDF 1 つだけのメールは、文字を読み取れなくても、請求書とみて処理する
                $one = $null
                if ($attObjs.Count -eq 1) { $one = $attObjs[0] }
                if ($UnreadableBySubject -and $one -and $otherNamed -eq 0 -and [string]$one.Kind -eq 'PDF' -and -not [string]$one.From -and $readChars -le $UnreadableMaxChars -and (Test-SubjectInvoice $subject)) {
                    $one.Level = 'strong'
                    $one.Why = '件名に「請求書」があり、添付は PDF 1 つ'
                    $row.判定 = '処理する'; $row.BySubject = $true
                    $row.理由 = '件名に「請求書」があり、添付は PDF 1 つ（' + [string]$one.Name + '）。添付の文字は読み取れないが、請求書とみて処理します（添付から読み取れた文字：' + $readChars + ' 文字' + $rotateNote + '）。中身を確認してください'
                }
            }
        }
    }

    # --- リンクの入口：添付がない（または添付は請求書でない）メール ---
    if (-not $row.判定) {
        $links = @()
        if ($textHasWeak) { $links = @(Get-InvoiceLinks $body $htmlBody) }
        if ($links.Count -gt 0) {
            $hosts = @($links | ForEach-Object { try { ([Uri]$_).Host.ToLower() -replace '\.', '[.]' } catch { } } | Where-Object { $_ } | Select-Object -Unique -First 5)
            $row.判定 = '要確認（リンク）'
            $strongLinks = @($links | Where-Object { Test-StrongLink $_ $body $htmlBody })
            # CSV に載せる、リンクの URL そのもの（請求書用らしいリンクがあればそれ。なければ見つかったリンク。5つまで）
            $urlList = $links
            if ($strongLinks.Count -gt 0) { $urlList = $strongLinks }
            try { $row.リンクURL = (@($urlList | ForEach-Object { [string]$_ } | Where-Object { $_ } | Select-Object -Unique -First 5) -join ' ') } catch { }
            if ($strongLinks.Count -gt 0) {
                $hosts = @($strongLinks | ForEach-Object { try { ([Uri]$_).Host.ToLower() -replace '\.', '[.]' } catch { } } | Where-Object { $_ } | Select-Object -Unique -First 5)
                $row.理由 = '請求書を受け取るリンクがある（リンクの近くに「請求」、または請求書サービスのリンク）（リンク先：' + ($hosts -join '、') + '）'
            } else {
                $row.理由 = '件名・本文に「請求」があり、リンクもあるが、請求書用のリンクかは不明（リンク先：' + ($hosts -join '、') + '）'
                $row.LinkWeak = $true
            }
        } else {
            # 添付もリンクもないが、人が控えを取っているお知らせ（カードの支払い金額の確定など）は、確認に回す
            $nw = ''
            $subjFlat = ConvertTo-MatchText $subject
            foreach ($w in @($Flow.NoticeSubjectKeywords | Where-Object { $_ })) {
                $ww = ConvertTo-MatchText ([string]$w)
                if ($ww -and $subjFlat -and $subjFlat.IndexOf($ww, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $nw = [string]$w; break }
            }
            if ($nw -and $NoticeCopy -and $attObjs.Count -eq 0 -and -not (Test-ReplySubject $subject)) {
                $row.判定 = '処理する'; $row.NoticeOnly = $true
                $row.理由 = "件名に「$nw」（支払い金額などのお知らせ。添付・リンクはありません。メールだけコピーします）"
            } elseif ($nw) {
                $row.判定 = '要確認'; $row.理由 = "件名に「$nw」（支払い金額などのお知らせ。添付・リンクはありません。控えが必要か確認してください）"
            } else {
                $row.判定 = '対象外'; $row.Listed = $CheckMode
                if ($attObjs.Count -eq 0) { $row.理由 = '添付（PDF・画像・ZIP）がなく、請求書のリンクも見当たらない' }
                else { $row.理由 = '添付の中にもファイル名にも「請求」がなく、請求書のリンクも見当たらない' }
                if ($textHasWeak) { $row.理由 += '（件名・本文に「請求」はあり）' }
            }
        }
    }

    # --- 処理する場合の、月・コピー先・格納先・ファイル名 ---
    if ($row.判定 -eq '処理する') {
        $dated = @($attObjs | Where-Object { $_.Level -eq 'strong' -and $_.Date }) | Select-Object -First 1
        if (-not $dated) { $dated = @($attObjs | Where-Object { $_.Date }) | Select-Object -First 1 }
        $monthOnly = $null
        if (-not $dated) {
            # 年月日を読み取れないときは、「○年○月分」などの月を使う
            $monthOnly = @($attObjs | Where-Object { $_.Level -eq 'strong' -and $_.MonthDate }) | Select-Object -First 1
            if (-not $monthOnly) { $monthOnly = @($attObjs | Where-Object { $_.MonthDate }) | Select-Object -First 1 }
        }
        if ($row.NoticeOnly) { $invDate = $Received; $row.請求日 = 'お知らせのメール（受信した月で処理）'; $row.DateSource = '受信した月' }
        elseif ($dated) { $invDate = [datetime]$dated.Date; $row.請求日 = $invDate.ToString('yyyy/MM/dd'); $row.DateSource = '年月日' }
        elseif ($monthOnly) { $invDate = [datetime]$monthOnly.MonthDate; $row.請求日 = $invDate.ToString('yyyy/MM') + '（月だけ読み取り）'; $row.DateSource = [string]$monthOnly.MonthSource }
        else {
            # 添付から日付を読み取れないときは、ファイル名 → 件名 の「10月分」「11月請求書」などの月を使う
            $nm = $null; $nmSrc = ''
            foreach ($sa in @($attObjs | Where-Object { $_.Level -eq 'strong' })) {
                if (-not $nm) { try { $nm = Find-NameMonth ([string]$sa.Name) $Received } catch { $nm = $null }; if ($nm) { $nmSrc = 'ファイル名の月' } }
            }
            if (-not $nm) { try { $nm = Find-NameMonth $subject $Received } catch { $nm = $null }; if ($nm) { $nmSrc = '件名の月' } }
            if ($nm) {
                $invDate = [datetime]$nm; $row.請求日 = $invDate.ToString('yyyy/MM') + '（' + $nmSrc + 'から）'; $row.DateSource = $nmSrc
            }
            elseif ($Received.Day -le $FallbackPrevDay) {
                # 月初めに届いた請求書は、前の月の請求書であることが多い
                $invDate = $Received.Date.AddDays(1 - $Received.Day).AddMonths(-1)
                $row.請求日 = "読み取れず（受信が月初め（$FallbackPrevDay 日まで）のため、前の月で処理）"; $row.DateSource = '受信の前の月（月初めの受信）'
            } else {
                $invDate = $Received; $row.請求日 = '読み取れず（受信した月で処理）'; $row.DateSource = '受信した月'
            }
            $dm = @($attObjs | Where-Object { $_.Level -eq 'strong' }) | Select-Object -First 1
            if ($dm) { if ($dm.DateMiss) { $row.DateMiss = [string]$dm.DateMiss } else { $row.DateMiss = '添付の文字をほとんど読み取れていない' } }
        }
        $row.CopyFolderName = ([string]$Olk.CopyFolderName).Replace('{M}', [string]$invDate.Month).Replace('{MM}', $invDate.ToString('MM')).Replace('{yyyy}', $invDate.ToString('yyyy'))
        $yearName  = ([string]$Sto.YearFolder).Replace('{yyyy}', $invDate.ToString('yyyy'))
        $monthName = ([string]$Sto.MonthFolder).Replace('{M}', [string]$invDate.Month).Replace('{MM}', $invDate.ToString('MM'))
        $row.DestDir = Join-Path (Join-Path $storageRoot $yearName) $monthName
        $row.CopyExists = $copied.ContainsKey($row.MessageId)
        $mailCompany = ''
        $mc = @($attObjs | Where-Object { $_.Level -eq 'strong' -and $_.Company }) | Select-Object -First 1
        if (-not $mc) { $mc = @($attObjs | Where-Object { $_.Company }) | Select-Object -First 1 }
        $mcWeak = $false; $mcAlt = ''; $mcAltFrom = ''
        if ($mc) { $mailCompany = [string]$mc.Company; $mcWeak = [bool]$mc.CompanyWeak; $mcAlt = [string]$mc.CompanyAlt; $mcAltFrom = [string]$mc.CompanyAltFrom }
        # ファイル名に入れる内容（〇〇様邸 など）が添付から読み取れないときのために、件名・本文からも探しておく
        $mailContent = ''
        try { $mailContent = Find-ContentPattern $subject } catch { }
        $bodyHead = [string]$body
        if ($bodyHead.Length -gt 3000) { $bodyHead = $bodyHead.Substring(0, 3000) }
        if (-not $mailContent) { try { $mailContent = Find-ContentPattern $bodyHead } catch { } }
        # 格納するのは、請求書と判断した添付（PDF・画像）だけ。ほかの添付は格納しない
        $row.Files = @($attObjs | Where-Object { $_.Level -eq 'strong' } | ForEach-Object {
            $comp = [string]$_.Company
            $cfrom = [string]$_.CompanyFrom
            $cweak = [bool]$_.CompanyWeak; $calt = [string]$_.CompanyAlt; $caltFrom = [string]$_.CompanyAltFrom
            if (-not $comp) { $comp = $mailCompany; $cfrom = ''; $cweak = $mcWeak; $calt = $mcAlt; $caltFrom = $mcAltFrom }
            # 月：請求書と判断した添付は、その添付から読み取った月。読み取れない添付は、このメールの月（格納先と同じ）
            $fm = $invDate
            if ($_.Level -eq 'strong') { if ($_.Date) { $fm = [datetime]$_.Date } elseif ($_.MonthDate) { $fm = [datetime]$_.MonthDate } }
            # 内容：元のファイル名の「〇〇様邸」など → その添付から読み取ったもの（読み違いらしいものは使わない）→ 件名・本文 → ファイル名・件名の工事名らしい部分
            $ocrCont = [string]$_.Content
            $orgName = [string]$_.Name
            $orgTemp = $_.Temp
            $cont = ''
            try { $cont = [string](Select-Content $ocrCont $orgName ([string]$subject) $bodyHead $mailContent) } catch { $cont = $ocrCont }
            [pscustomobject]@{ Name = (Get-SaveName $orgName $comp $cont $fm); Temp = $orgTemp; NoContent = (-not $cont); CompanyFrom = $cfrom; Company = $comp; CompanyWeak = $cweak; CompanyAlt = $calt; CompanyAltFrom = $caltFrom; OrgName = $orgName; Content = $cont; Month = $fm }
        })
        $row.格納するファイル名 = (@($row.Files | ForEach-Object { $_.Name }) -join ' / ')
        if (-not $mailCompany) { $row.格納するファイル名 += '（会社名は読み取れず）' }
        $fromNotes = @($row.Files | ForEach-Object { [string]$_.CompanyFrom } | Where-Object { $_ -and $_ -ne '請求書' -and $_ -ne '請求書とメール' } | Select-Object -Unique)
        if ($fromNotes.Count -gt 0) { $row.格納するファイル名 += '（会社名の決め手：' + ($fromNotes -join '・') + '）' }
        if (@($row.Files | Where-Object { $_.NoContent }).Count -gt 0) {
            if ($mailCompany) { $row.格納するファイル名 += "（内容は読み取れず、「$($UnknownContent)」としています）" } else { $row.格納するファイル名 += '（内容も読み取れず、元のファイル名のまま）' }
        }
        $notStored = $attObjs.Count - @($row.Files).Count
        if ($notStored -gt 0) { $row.格納するファイル名 += "（請求書と判断できない添付 $notStored 件は格納しません）" }
        if ($FileNameMonth -and ($row.DateSource -eq '受信した月' -or $row.DateSource -like '受信の前の月*')) { $row.格納するファイル名 += '（月は添付から読み取れず、受信日から決めた月）' }
        $row.コピー先 = $copyLabel + '\' + $row.CopyFolderName
        if ($row.CopyExists) { $row.コピー先 += '（コピー済み）' }
        $row.格納先 = $row.DestDir
        if ($row.NoticeOnly) {
            # お知らせのメール：格納するファイルはない（メールだけコピーする）
            $row.Files = @()
            $row.格納するファイル名 = '（格納するファイルはありません。メールだけコピーします）'
            $row.格納先 = ''
        }
        elseif ($row.BySubject) { $row.格納するファイル名 += '（添付の文字は読み取れていません。件名で請求書と判断）' }
    }
    return $row
}

# 処理しないメールの一時ファイルは、すぐ消す
function Clear-RowTemps {
    param($Row)
    if ($Row.判定 -eq '処理する') { return }
    foreach ($t in @($Row.Temps)) { if ($t) { Remove-Item -LiteralPath $t -Force -ErrorAction SilentlyContinue } }
}

# 会社名の確かめ（調べたメール全体を見て）
#   請求書の文字だけで決めた会社名（業者一覧にもメールにも裏付けがないもの）が、ほかの差出人（2つ以上）のメールの
#   件名・添付ファイル名にも出てくるときは、発行元ではなく、工事の名前に入っている会社（施主など）とみなして、会社名を付け直す
function Repair-ProjectCompany {
    param($Rows)
    $texts = @()
    foreach ($r in $Rows) {
        $key = [string]$r.SenderAdr
        if (-not $key) { $key = [string]$r.差出人 }
        $texts += [pscustomobject]@{ Key = $key; Text = (ConvertTo-MatchText (([string]$r.件名) + ' ' + ([string]$r.添付ファイル))) }
    }
    $fixed = 0
    foreach ($r in $Rows) {
        if ($r.判定 -ne '処理する') { continue }
        $myKey = [string]$r.SenderAdr
        if (-not $myKey) { $myKey = [string]$r.差出人 }
        $dropped = @()
        foreach ($f in @($r.Files)) {
            if (-not $f.CompanyWeak -or -not $f.Company) { continue }
            $core = Get-CompanyShort ([string]$f.Company)
            if ($core.Length -lt 3) { continue }
            $others = @{}
            foreach ($t in $texts) {
                if ($t.Key -eq $myKey) { continue }
                if ($t.Text -and $t.Text.IndexOf($core, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $others[$t.Key] = $true }
            }
            if ($others.Count -lt 2) { continue }
            $oldName = [string]$f.Name
            $f.Company = [string]$f.CompanyAlt
            $f.CompanyFrom = [string]$f.CompanyAltFrom
            $f.CompanyWeak = $false
            $f.Name = Get-SaveName ([string]$f.OrgName) ([string]$f.Company) ([string]$f.Content) $f.Month
            if ($oldName -and $oldName -ne $f.Name) { $r.格納するファイル名 = ([string]$r.格納するファイル名).Replace($oldName, [string]$f.Name) }
            if ($dropped -notcontains $core) { $dropped += $core }
            $fixed++
        }
        if ($dropped.Count -gt 0) {
            $r.格納するファイル名 += '（「' + ($dropped -join '」「') + '」は、ほかの会社のメールにも出てくる名前のため、会社名にしていません'
            $alts = @($r.Files | ForEach-Object { [string]$_.CompanyFrom } | Where-Object { $_ -and $_ -ne '請求書' -and $_ -ne '請求書とメール' } | Select-Object -Unique)
            if ($alts.Count -gt 0) { $r.格納するファイル名 += '。会社名の決め手：' + ($alts -join '・') }
            $r.格納するファイル名 += '）'
        }
    }
    return $fixed
}

# 再送・訂正版への差し替え（調べたメール全体を見て）
#   同じ差出人の2通（古い A、新しい B）で、B に「再送」「訂正」などの言葉があり、添付が「同じ請求書の別の版」と言えるとき：
#     ・A がまだ処理前      → A のその添付は格納しない（添付がなくなれば A は「スキップ」。コピーもしない）
#     ・A は処理済み、B が今回 → 前に格納した A のファイルを「差し替え前」フォルダへ移す（消さない）。A のメールのコピーには触らない
#   「同じ請求書の別の版」＝ 中身は違い、かつ
#     ① 元のファイル名が（「再送」「訂正」などを除いて）同じ。ただし「請求書.pdf」のようなありふれた名前は、格納するファイル名も同じときだけ
#     ② ファイル名が違うときは、件名が（同じく除いて）同じで、どちらのメールも請求書の添付が1つ、かつ件名かファイル名に「再送」などがあるとき
# 2つの添付（古い $Fa、新しい $Fb）が「同じ請求書の別の版」と言えるか（中身が違うことは、呼ぶ側で確かめる）
function Test-ResentPair {
    param($Fa, $Fb, $RowA, $RowB, [int]$CountA, [int]$CountB)
    $fbMark = [bool](Test-ResendMark ([string]$Fb.OrgName))
    if (-not $RowB.ResendMark -and -not $fbMark) { return [bool](Test-ReissuePair $Fa $Fb $RowA $RowB) }
    $ka = Get-ResendKey ([string]$Fa.OrgName) $true
    $kb = Get-ResendKey ([string]$Fb.OrgName) $true
    if ($ka -and $ka -eq $kb) {
        if ($ka.Length -lt 4 -or $ka -match '^(?:御|ご)?請求書?$') { return ([string]$Fa.Name -eq [string]$Fb.Name) }
        return $true
    }
    if ($CountA -eq 1 -and $CountB -eq 1 -and ($RowB.ResendSubject -or $fbMark)) {
        $sa = Get-ResendKey ([string]$RowA.件名) $false
        $sb = Get-ResendKey ([string]$RowB.件名) $false
        if ($sa.Length -ge 4 -and $sa -eq $sb) { return $true }
    }
    return $false
}
# 照合用：このメールより後に、同じ差出人から「再送・訂正版」が届いているか。あれば「12/1 17:05「件名」」の形で返す
function Find-NewerVersion {
    param($Row, $Candidates)
    if (-not $ReplaceResent) { return '' }
    $ta = Get-RowTime $Row
    $filesA = @($Row.Files)
    if ($ta -eq [datetime]::MinValue -or $filesA.Count -eq 0) { return '' }
    foreach ($b in $Candidates) {
        if ($b.判定 -ne '処理する' -or [string]$b.EntryID -eq [string]$Row.EntryID) { continue }
        $tb = Get-RowTime $b
        if ($tb -le $ta -or ($tb - $ta).TotalDays -gt $ResendDays) { continue }
        $filesB = @($b.Files)
        if ($filesB.Count -eq 0) { continue }
        # 中身が同じ添付があるメールは、差し替えではない（同じファイルの送り直し）
        $bh = @($b.Hashes)
        if (@(@($Row.Hashes) | Where-Object { $_ -and ($bh -contains $_) }).Count -gt 0) { continue }
        foreach ($fb in $filesB) {
            foreach ($fa in $filesA) {
                if (Test-ResentPair $fa $fb $Row $b $filesA.Count $filesB.Count) { return ($tb.ToString('M/d HH:mm') + '「' + [string]$b.件名 + '」') }
            }
        }
    }
    return ''
}
$script:ResentCache = @{}
function Get-ResentFiles {
    param($Row, [bool]$IsTodo)
    $key = [string]$Row.EntryID
    if ($script:ResentCache.ContainsKey($key)) { return }
    $list = @()
    if ($IsTodo) {
        $idx = 0
        foreach ($f in @($Row.Files)) {
            $h = ''
            try { $h = Get-FileSha256 $f.Temp } catch { }
            $list += [pscustomobject]@{ OrgName = [string]$f.OrgName; Name = [string]$f.Name; Hash = $h; DestDir = [string]$Row.DestDir; Idx = $idx }
            $idx++
        }
    } else {
        # 処理済みのメールは、添付を調べ直す（文字認識の結果は保存してあるものを使うので、時間はかからない）
        $mail = $null; $jr = $null
        try {
            if ($Row.StoreID) { $mail = $ns.GetItemFromID($Row.EntryID, $Row.StoreID) } else { $mail = $ns.GetItemFromID($Row.EntryID) }
            $jr = Get-MailJudgement $mail ([datetime]$mail.ReceivedTime) ([string]$Row.StoreID) $true
            if ($jr.判定 -eq '処理する') {
                foreach ($f in @($jr.Files)) {
                    $h = ''
                    try { $h = Get-FileSha256 $f.Temp } catch { }
                    $list += [pscustomobject]@{ OrgName = [string]$f.OrgName; Name = [string]$f.Name; Hash = $h; DestDir = [string]$jr.DestDir; Idx = -1 }
                }
            }
        } catch { }
        finally {
            if ($jr) { foreach ($t in @($jr.Temps)) { if ($t) { Remove-Item -LiteralPath $t -Force -ErrorAction SilentlyContinue } } }
            if ($mail) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) } catch { } }
        }
    }
    $script:ResentCache[$key] = $list
}
function Resolve-ResentMails {
    param($Rows)
    if (-not $ReplaceResent) { return 0 }
    $script:ResentCache = @{}
    $changed = 0
    # 差出人ごとに、「処理する」と「処理済み」のメールをまとめる
    $groups = @{}
    $todoSet = @{}
    foreach ($r in $Rows) {
        if (-not $r.EntryID) { continue }
        $isTodo = ($r.判定 -eq '処理する')
        $isDone = ($r.判定 -eq '処理済み')
        if (-not $isTodo -and -not $isDone) { continue }
        $key = [string]$r.SenderAdr
        if (-not $key) { $key = [string]$r.差出人 }
        if (-not $key) { continue }
        if (-not $groups.ContainsKey($key)) { $groups[$key] = New-Object System.Collections.Generic.List[object] }
        $groups[$key].Add($r)
        if ($isTodo) { $todoSet[[string]$r.EntryID] = $true }
    }
    $dropped = @{}    # 古いメール（処理前）の EntryID → 格納しないことにした添付（Files の中の番号）
    foreach ($key in @($groups.Keys)) {
        $list = @($groups[$key] | Sort-Object { Get-RowTime $_ })
        if ($list.Count -lt 2) { continue }
        if (@($list | Where-Object { $todoSet.ContainsKey([string]$_.EntryID) }).Count -eq 0) { continue }
        for ($bi = $list.Count - 1; $bi -ge 1; $bi--) {
            $b = $list[$bi]
            $tb = Get-RowTime $b
            $bTodo = $todoSet.ContainsKey([string]$b.EntryID)
            for ($ai = $bi - 1; $ai -ge 0; $ai--) {
                $a = $list[$ai]
                $ta = Get-RowTime $a
                $aTodo = $todoSet.ContainsKey([string]$a.EntryID)
                if (-not $aTodo -and -not $bTodo) { continue }
                if ($ta -eq [datetime]::MinValue -or $tb -le $ta) { continue }
                if (($tb - $ta).TotalDays -gt $ResendDays) { continue }
                Get-ResentFiles $b $bTodo
                $filesB = @($script:ResentCache[[string]$b.EntryID])
                if ($filesB.Count -eq 0) { continue }
                # 新しいほうに「再送」「訂正」などの言葉がなければ、数日のうちに届いたものだけ調べる（言葉なしの出し直し）
                $nameMark = (@($filesB | Where-Object { Test-ResendMark ([string]$_.OrgName) }).Count -gt 0)
                if (-not $b.ResendMark -and -not $nameMark -and ($ReissueDays -le 0 -or ($tb - $ta).TotalDays -gt $ReissueDays)) { continue }
                Get-ResentFiles $a $aTodo
                $filesA = @($script:ResentCache[[string]$a.EntryID])
                if ($filesA.Count -eq 0) { continue }
                foreach ($fb in $filesB) {
                    foreach ($fa in $filesA) {
                        if (-not $fa.Hash -or -not $fb.Hash -or $fa.Hash -eq $fb.Hash) { continue }
                        if (-not (Test-ResentPair $fa $fb $a $b $filesA.Count $filesB.Count)) { continue }
                        $newer = $tb.ToString('M/d HH:mm') + '「' + [string]$b.件名 + '」'
                        if ($aTodo) {
                            # 古いほうは、まだ処理前：その添付は格納しない
                            $ak = [string]$a.EntryID
                            if (-not $dropped.ContainsKey($ak)) { $dropped[$ak] = [pscustomobject]@{ Row = $a; Idx = @(); Newer = $newer } }
                            if (@($dropped[$ak].Idx) -notcontains [int]$fa.Idx) { $dropped[$ak].Idx = @($dropped[$ak].Idx) + [int]$fa.Idx }
                        }
                        elseif ($bTodo) {
                            # 古いほうは、処理済み：前に格納したファイル（中身が同じもの）を探して、「差し替え前」へ移す予定にする
                            $oldPath = ''
                            foreach ($dir in @(([string]$fa.DestDir), ([string]$b.DestDir)) | Select-Object -Unique) {
                                if ($oldPath -or -not $dir -or -not (Test-Path -LiteralPath $dir -PathType Container)) { continue }
                                foreach ($sf in @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue)) {
                                    try { if ((Get-FileSha256 $sf.FullName) -eq $fa.Hash) { $oldPath = $sf.FullName; break } } catch { }
                                }
                            }
                            if ($oldPath -and (@($b.Replaces) -notcontains $oldPath)) {
                                $b.Replaces = @($b.Replaces) + $oldPath
                                $b.格納するファイル名 = [string]$b.格納するファイル名 + '（前に格納した「' + (Split-Path -Leaf $oldPath) + '」は、この再送・訂正版と入れ替えます。古いファイルは消さずに「' + $ReplacedFolderName + '」フォルダへ移します）'
                                $changed++
                            }
                        }
                    }
                }
            }
        }
    }
    # 古いメール（処理前）から、格納しない添付を外す
    foreach ($ak in @($dropped.Keys)) {
        $d = $dropped[$ak]
        $a = $d.Row
        $all = @($a.Files)
        $oldNames = (@($all | ForEach-Object { $_.Name }) -join ' / ')
        $keep = @(); $gone = @()
        for ($fi = 0; $fi -lt $all.Count; $fi++) {
            if (@($d.Idx) -contains $fi) {
                $gone += [string]$all[$fi].OrgName
                if ($all[$fi].Temp) { Remove-Item -LiteralPath $all[$fi].Temp -Force -ErrorAction SilentlyContinue }
            } else { $keep += $all[$fi] }
        }
        $a.Files = $keep
        if ($keep.Count -eq 0) {
            $a.判定 = 'スキップ'
            $a.理由 = 'あとから再送・訂正版が届いているため、このメールは処理しません（新しいほう：' + $d.Newer + '）'
            $a.コピー先 = ''; $a.格納先 = ''; $a.格納するファイル名 = ''
            foreach ($t in @($a.Temps)) { if ($t) { Remove-Item -LiteralPath $t -Force -ErrorAction SilentlyContinue } }
        } else {
            $newNames = (@($keep | ForEach-Object { $_.Name }) -join ' / ')
            $txt = [string]$a.格納するファイル名
            if ($oldNames -and $txt.StartsWith($oldNames)) { $txt = $newNames + $txt.Substring($oldNames.Length) }
            $a.格納するファイル名 = $txt + '（「' + ($gone -join '」「') + '」は、あとから再送・訂正版が届いているため格納しません。新しいほう：' + $d.Newer + '）'
        }
        $changed++
    }
    return $changed
}

# ---------------------------------------------------------------------------
# メールを開くリンク（seikyumail:）の登録：結果画面の「Outlook でメールを開く」ボタンで、メールを Outlook で開けるようにする
#   このパソコンの、今のユーザーだけの登録（HKEY_CURRENT_USER）。管理者の権限はいらない。取り消しもできる
#   ・未処理チェック（-Watch）のたびに、登録がなければ（または、この版のものと違っていれば）自動で登録する
#     （止めるときは、config.json の "Watch" に "AutoLinkSetup": false）
#   ・手動（-LinkSetup、system\リンクの登録.bat）：登録・取り消しを、聞いてから行う
# ---------------------------------------------------------------------------
$LinkReg = 'HKCU:\Software\Classes\seikyumail'
function Get-MailLinkPaths {
    $dir = Join-Path $env:LOCALAPPDATA 'SeikyuMailLink'
    $handler = Join-Path $dir 'Open-Mail.ps1'
    return [pscustomobject]@{
        Dir = $dir; Handler = $handler; Source = (Join-Path $ScriptDir 'Open-Mail.ps1')
        Command = ('powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $handler + '" "%1"')
    }
}
# 今の登録が、この版のものと同じなら $true（同じなら、何も書きかえない）
function Test-MailLink {
    $lp = Get-MailLinkPaths
    $cmdKey = $LinkReg + '\shell\open\command'
    if (-not (Test-Path -LiteralPath $cmdKey)) { return $false }
    if (-not (Test-Path -LiteralPath $lp.Handler -PathType Leaf)) { return $false }
    if (-not (Test-Path -LiteralPath $lp.Source -PathType Leaf)) { return $false }
    $cmd = ''
    try { $cmd = [string](Get-ItemProperty -LiteralPath $cmdKey).'(default)' } catch { $cmd = '' }
    if ($cmd -ne [string]$lp.Command) { return $false }
    $proto = $null
    try { $proto = (Get-ItemProperty -LiteralPath $LinkReg).'URL Protocol' } catch { $proto = $null }
    if ($null -eq $proto) { return $false }
    if ((Get-FileSha256 $lp.Handler) -ne (Get-FileSha256 $lp.Source)) { return $false }
    return $true
}
function Register-MailLink {
    $lp = Get-MailLinkPaths
    if (-not (Test-Path -LiteralPath $lp.Source -PathType Leaf)) { throw "system フォルダに Open-Mail.ps1 が見つかりません: $($lp.Source)" }
    if (-not (Test-Path -LiteralPath $lp.Dir)) { New-Item -ItemType Directory -Path $lp.Dir -Force | Out-Null }
    Copy-Item -LiteralPath $lp.Source -Destination $lp.Handler -Force
    New-Item -Path ($LinkReg + '\shell\open\command') -Force | Out-Null
    Set-Item -LiteralPath $LinkReg -Value 'URL:Open invoice mail in Outlook'
    New-ItemProperty -LiteralPath $LinkReg -Name 'URL Protocol' -Value '' -PropertyType String -Force | Out-Null
    Set-Item -LiteralPath ($LinkReg + '\shell\open\command') -Value ([string]$lp.Command)
}
if ($LinkSetup) {
    $linkReg = $LinkReg
    $linkPaths = Get-MailLinkPaths
    $linkDir = [string]$linkPaths.Dir
    $linkHandler = [string]$linkPaths.Handler
    Write-Host "請求メール 未処理チェック版 版: $ToolVersion"
    Write-Host ''
    Write-Host '結果画面の「Outlook でメールを開く」ボタン（一覧表では番号・件名）で、そのメールを Outlook で開けるようにします。'
    Write-Host '（この登録は、「未処理チェック.bat」を実行したときに自動で行われます。ここでは、手動での登録と、取り消しができます）'
    Write-Host '行うことは、次の2つだけです（このパソコンの、あなたのユーザーだけ。管理者の権限はいりません）。'
    Write-Host ('  1. メールを開くための小さなプログラムを置く : ' + $linkHandler)
    Write-Host '  2. 「seikyumail:」で始まるリンクを、そのプログラムで開くように登録する'
    Write-Host '     （登録先：HKEY_CURRENT_USER\Software\Classes\seikyumail）'
    Write-Host 'メールやファイルには、さわりません。'
    Write-Host ''
    if (Test-Path -LiteralPath $linkReg) { Write-Host '今の状態 : 登録済み' } else { Write-Host '今の状態 : まだ登録していません' }
    $linkAns = Read-Host '登録するときは yes、登録を取り消すときは remove と入力して Enter（それ以外は何もせず終了）'
    if ($linkAns -eq 'yes') {
        Register-MailLink
        Write-Host '登録しました。' -ForegroundColor Green
        Write-Host 'ボタン（または番号・件名）を押すと、ブラウザーが「開きますか」と聞いてくることがあります。そのときは「開く」を押してください。'
        Write-Host '（Outlook は開いたままにしておいてください）'
    }
    elseif ($linkAns -eq 'remove') {
        if (Test-Path -LiteralPath $linkReg) { Remove-Item -LiteralPath $linkReg -Recurse -Force }
        if (Test-Path -LiteralPath $linkDir) { Remove-Item -LiteralPath $linkDir -Recurse -Force }
        Write-Host '登録を取り消しました。' -ForegroundColor Green
        Write-Host '（「未処理チェック.bat」を実行すると、また自動で登録されます。登録したくないときは、system\config.json の "Watch" に "AutoLinkSetup": false を書いてください）'
    }
    else { Write-Host '何も変更せずに終了しました。' }
    exit 0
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
Write-Host "請求メール 未処理チェック版 版: $ToolVersion"
Write-Host "文字認識キャッシュの保存先: $CacheDir"
if ($script:CacheMoved -gt 0) { Write-Host "  （前の置き場所 system\ocr_cache にあった記録 $($script:CacheMoved) 件を、ここへ写しました）" }
# 未処理チェック：結果画面の「Outlook でメールを開く」ボタンを使えるように、登録がなければ自動で登録する（メールやファイルにはさわらない）
if ($Watch) {
    $wAutoLink = $true
    try { if ($Config.Watch -and ($Config.Watch.PSObject.Properties.Name -contains 'AutoLinkSetup')) { $wAutoLink = [bool]$Config.Watch.AutoLinkSetup } } catch { }
    if ($wAutoLink) {
        try {
            if (-not (Test-MailLink)) {
                Register-MailLink
                Write-Host '結果画面の「Outlook でメールを開く」ボタンを使えるように、このパソコンに登録しました（初回と更新時のみ。メールやファイルは変更しません）。' -ForegroundColor Green
            }
        } catch {
            Write-Host ('※ 「Outlook でメールを開く」ボタンの登録ができませんでした（未処理チェックは続行します）: ' + $_.Exception.Message) -ForegroundColor Yellow
        }
    }
}
Write-Host 'Outlook に接続しています...（処理が完了するまで Outlook を終了しないでください）'
$outlook = New-Object -ComObject Outlook.Application
$ns      = $outlook.GetNamespace('MAPI')
$mailbox = [string]$Olk.Mailbox
$markCategory = [string]$Olk.MarkCategory
# 未処理チェックのコピーに残さない分類項目：ツールのしるし（MarkCategory）、人の「処理済み」のしるし（Check.DoneCategories）、CopyRemoveCategories
$TagDropNames = @()
foreach ($tn in (@($markCategory) + @($HumanDoneCategories) + @($CopyDropCategories))) { if ($tn -and ($TagDropNames -notcontains [string]$tn)) { $TagDropNames += [string]$tn } }
# 処理したメールに、しるしの分類項目を付けるか。初期値は false（付けない。コピー元にもコピー先にも、分類項目を付けない）
#   付けるときだけ、config.json の "Outlook" に "AddMarkCategory": true を書く
$addMark = $false
if ($null -ne $Olk.AddMarkCategory) { $addMark = [bool]$Olk.AddMarkCategory }
$markOriginal = $false
if ($addMark -and $null -ne $Olk.MarkOriginal) { $markOriginal = [bool]$Olk.MarkOriginal }
$copied = @{}
$copyLabel = [string]$Olk.CopyRoot
$copyMailbox = $mailbox
$storageRoot = Resolve-LocalPath ([string]$Sto.Root)

$rows  = New-Object System.Collections.Generic.List[object]
$count = 0
$hidden = 0
$fatal = ''
$logDir = Resolve-LocalPath ([string]$Config.Log.Folder)
if (-not (Test-Path -LiteralPath $logDir)) { New-Item -ItemType Directory -Path $logDir -Force | Out-Null }
$stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')

if ($Open) {
    # =======================================================================
    # メールを開く：いちばん新しい一覧の「番号」を入力すると、そのメールを Outlook で開く（開くだけで、何も変更しない）
    # =======================================================================
    $idsFile = @(Get-ChildItem -LiteralPath $logDir -Filter '*.ids' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending) | Select-Object -First 1
    if (-not $idsFile) {
        Write-Host '一覧がまだありません。先に「未処理チェック.bat」を実行してください。' -ForegroundColor Yellow
    } else {
        $ids = @{}
        foreach ($ln in [System.IO.File]::ReadAllLines($idsFile.FullName)) {
            $pp = @(([string]$ln).Split("`t"))
            if ($pp.Count -ge 2 -and $pp[0]) { $ids[[string]$pp[0]] = $pp }
        }
        Write-Host ''
        Write-Host ('一覧 : ' + [IO.Path]::ChangeExtension($idsFile.Name, '.html') + "（いちばん新しい一覧。メール $($ids.Count) 通）")
        while ($true) {
            $openAns = [string](Read-Host '開きたいメールの番号を入力して Enter（何も入れずに Enter で終了）')
            $openAns = $openAns.Normalize([Text.NormalizationForm]::FormKC).Trim()
            if (-not $openAns) { break }
            if (-not $ids.ContainsKey($openAns)) { Write-Host '  その番号は、一覧にありません。' -ForegroundColor Yellow; continue }
            $pp = $ids[$openAns]
            try {
                if ($pp.Count -ge 3 -and $pp[2]) { $openItem = $ns.GetItemFromID($pp[1], $pp[2]) } else { $openItem = $ns.GetItemFromID($pp[1]) }
                $openItem.Display()
                Write-Host ('  開きました : ' + [string]$openItem.Subject)
            } catch { Write-Host ('  開けませんでした（メールが移動・削除された可能性があります）: ' + $_.Exception.Message) -ForegroundColor Yellow }
        }
    }
    Remove-Item -LiteralPath $TempDir -Recurse -Force -ErrorAction SilentlyContinue
    exit 0
}

if ($WatchReset) {
    # =======================================================================
    # コピーのリセット（未処理チェック版）：このツールがコピーしたメールを片付けて、最初からやり直せるようにする
    #   ・さわるのは、コピー先（CopyMailbox\CopyRoot）のすぐ下の「○月分」「リンクの請求書」「要確認」フォルダの中のメールだけ
    #   ・元のメール（受信トレイ側）、担当者の控え（Check.Folder）、ほかのフォルダ、保存先のファイルには、一切さわらない
    #   ・メールは消さずに、その場所の「削除済みアイテム」へ移す（元に戻せる）。フォルダは消さない
    #   ・使えるのは、コピー先が、テスト用のデータファイル（調べるメールボックスとは別の場所）のときだけ
    #     （コピー先がふだんのメールボックスの中にあるとき、担当者の控えと重なるときは、何もせずに終わる）
    #   ・実行の前に、場所と件数を見せて、yes と入力されたときだけ実行する
    # =======================================================================
    function Stop-WatchReset {
        param([string]$Text)
        Write-Host ''
        Write-Host $Text -ForegroundColor Red
        Write-Host '何も変更せずに終了します。' -ForegroundColor Red
        Remove-Item -LiteralPath $TempDir -Recurse -Force -ErrorAction SilentlyContinue
        exit 1
    }
    # フォルダの場所が、同じか、どちらかがもう一方の中にあるか
    function Test-FolderOverlap {
        param([string]$A, [string]$B)
        $x = $A.TrimEnd([char]92); $y = $B.TrimEnd([char]92)
        if (-not $x -or -not $y) { return $true }
        if ($x -eq $y) { return $true }
        if ($x.StartsWith($y + '\', [StringComparison]::OrdinalIgnoreCase)) { return $true }
        if ($y.StartsWith($x + '\', [StringComparison]::OrdinalIgnoreCase)) { return $true }
        return $false
    }
    Write-Host ''
    Write-Host '================ コピーのリセット ================'
    if (-not ([string]$Olk.CopyRoot).Trim()) { Stop-WatchReset 'config.json の Outlook.CopyRoot（コピー先）が未設定のため、リセットできません。' }
    if (-not ([string]$Olk.CopyMailbox).Trim()) { Stop-WatchReset 'コピー先が通常のメールボックス内にあるため（config.json の Outlook.CopyMailbox が未設定）、リセットできません。リセットは、コピー先がテスト用のデータファイルのときだけ使えます。' }
    $rsFatal = ''; $rsStop = ''; $rsNone = ''
    $rsTargets = New-Object System.Collections.Generic.List[object]
    $rsFolders = @()
    $rsPlace = ''
    try {
        # コピー先のデータファイル（名前の空白の全角・半角の違いは気にしない）
        $copyMailbox = [string]$Olk.CopyMailbox
        $rsWant = ConvertTo-MatchText $copyMailbox
        $rsHits = @()
        foreach ($top in $ns.Folders) {
            if ((ConvertTo-MatchText ([string]$top.Name)) -eq $rsWant) { $rsHits += [string]$top.Name }
        }
        if ($rsHits.Count -eq 0) { $rsStop = "コピー先の「$copyMailbox」が Outlook に見つかりません。Outlook の左側に、その名前のデータファイルが表示されているかご確認ください。" }
        elseif ($rsHits.Count -gt 1) { $rsStop = "コピー先の「$copyMailbox」に当てはまるデータファイルが、Outlook に $($rsHits.Count) つあります（$($rsHits -join '、')）。どれがコピー先か決められないため、リセットできません。" }
        else { $copyMailbox = [string]$rsHits[0] }
        $rsRoot = $null
        if (-not $rsStop) {
            try { $rsRoot = Get-OutlookFolderByPath $ns $copyMailbox ([string]$Olk.CopyRoot) $false } catch { if (Test-OutlookDisconnected $_) { throw }; $rsRoot = $null }
            if (-not $rsRoot) { $rsNone = "コピー先フォルダ（$copyMailbox\$([string]$Olk.CopyRoot)）は、まだありません。リセット対象のメールはありません。" }
        }
        if ($rsRoot) {
            $rsRootPath = [string]$rsRoot.FolderPath
            $rsPlace = $rsRootPath.TrimStart([char]92)
            # 念のため 1：設定のコピー先（CopyMailbox）の中にあること
            if (-not $rsPlace.StartsWith(($copyMailbox + '\'), [StringComparison]::OrdinalIgnoreCase)) { $rsStop = "コピー先が設定の場所（$copyMailbox）と異なるため、リセットできません（$rsPlace）。" }
            # 念のため 2：調べるメールボックス（元のメールがある場所）とは、別のデータファイルであること
            if (-not $rsStop) {
                $rsMain = $null
                try { if ([string]::IsNullOrWhiteSpace($mailbox)) { $rsMain = $ns.GetDefaultFolder(6).Parent } else { $rsMain = $ns.Folders.Item($mailbox) } } catch { $rsMain = $null }
                if (-not $rsMain) { $rsStop = '調べるメールボックスの場所を確認できないため、リセットできません。' }
                elseif (([string]$rsMain.StoreID -eq [string]$rsRoot.StoreID) -or (Test-FolderOverlap ([string]$rsMain.FolderPath) $rsRootPath)) {
                    $rsStop = "コピー先（$rsPlace）が、調べるメールボックスと同じ場所にあるため、リセットできません。リセットは、コピー先がテスト用のデータファイルのときだけ使えます。"
                }
            }
            # 念のため 2b：コピー先のデータファイルが、Outlook データファイル（.pst）で、ふだん使うメールボックス（既定の場所）ではないこと
            #   確かめられないときは、止める（会社のメールボックスや共有メールボックスを、まちがって片付けないため）
            if (-not $rsStop) {
                $rsIsPst = $false; $rsIsDefault = $true
                try {
                    $rsStore = $rsRoot.Store
                    $rsFile = ([string]$rsStore.FilePath).Trim()
                    if (([int]$rsStore.ExchangeStoreType -eq 3) -and $rsFile.ToLower().EndsWith('.pst')) { $rsIsPst = $true }
                } catch { $rsIsPst = $false }
                try {
                    $rsDefId = [string]$ns.GetDefaultFolder(6).Parent.StoreID
                    if ($rsDefId -and ([string]$rsRoot.StoreID) -and ($rsDefId -ne [string]$rsRoot.StoreID)) { $rsIsDefault = $false }
                } catch { $rsIsDefault = $true }
                if ($rsIsDefault) { $rsStop = "コピー先（$rsPlace）が、ふだん使うメールボックスの中にあるため、リセットできません。リセットは、コピー先がテスト用のデータファイルのときだけ使えます。" }
                elseif (-not $rsIsPst) { $rsStop = "コピー先（$rsPlace）が、テスト用の Outlook データファイル（.pst）であることを確認できないため、リセットできません。リセットは、コピー先がテスト用のデータファイルのときだけ使えます。" }
            }
            # 念のため 2c：コピー先が「削除済みアイテム」の中にないこと（そこから消すと、元に戻せないため）
            if (-not $rsStop) {
                $rsTrashPath = ''
                try { $rsTrashPath = [string]$rsRoot.Store.GetDefaultFolder(3).FolderPath } catch { $rsTrashPath = '' }
                if ($rsTrashPath -and (Test-FolderOverlap $rsTrashPath $rsRootPath)) { $rsStop = "コピー先（$rsPlace）が「削除済みアイテム」の中にあるため、リセットできません（そこから消すと、元に戻せません）。" }
            }
            # 念のため 3：担当者の控え（Check.Folder）と重ならないこと
            if (-not $rsStop) {
                $rsHumanPath = ''
                try { $rsHumanPath = [string]$Config.Check.Folder } catch { $rsHumanPath = '' }
                if ($rsHumanPath) {
                    $rsHuman = $null
                    try { $rsHuman = Get-OutlookFolderByPath $ns $mailbox $rsHumanPath $false } catch { $rsHuman = $null }
                    if ($rsHuman -and (Test-FolderOverlap ([string]$rsHuman.FolderPath) $rsRootPath)) { $rsStop = "コピー先（$rsPlace）が、担当者の控えフォルダと同じ場所（または重なる場所）にあるため、リセットできません。" }
                }
            }
        }
        if ($rsRoot -and -not $rsStop) {
            # 対象のフォルダ：コピー先のすぐ下の「○月分」（CopyFolderName の形）と、「リンクの請求書」「要確認」
            $rsPat = '^' + ([regex]::Escape(([string]$Olk.CopyFolderName).Trim())).Replace('\{yyyy}', '[0-9]{4}').Replace('\{MM}', '[0-9]{2}').Replace('\{M}', '[0-9]{1,2}') + '$'
            $rsNames = @(@($WatchLinkFolder, $WatchCheckFolder) | Where-Object { $_ })
            foreach ($sub in $rsRoot.Folders) {
                $rsSubName = [string]$sub.Name
                if ((([string]$Olk.CopyFolderName).Trim() -and ($rsSubName -match $rsPat)) -or ($rsNames -contains $rsSubName)) { $rsFolders += $sub }
            }
            foreach ($folder in $rsFolders) {
                $rsFolderPath = [string]$folder.FolderPath
                $rsFolderStore = [string]$folder.StoreID
                if (-not $rsFolderPath -or -not $rsFolderStore -or -not $rsFolderPath.StartsWith(($rsRootPath.TrimEnd([char]92) + '\'), [StringComparison]::OrdinalIgnoreCase)) { throw 'コピー先のフォルダの場所を読み取れませんでした' }
                Write-Host ('コピー先を確認しています: ' + $rsFolderPath.TrimStart([char]92))
                foreach ($ci in $folder.Items) {
                    try {
                        if ($ci.Class -ne 43) { continue }
                        $rsWhen = ''
                        try { $rsWhen = ([datetime]$ci.ReceivedTime).ToString('yyyy/MM/dd HH:mm') } catch { $rsWhen = '' }
                        $rsEntry = [string]$ci.EntryID
                        if (-not $rsEntry) { throw 'メールの場所を読み取れませんでした' }
                        $rsTargets.Add([pscustomobject]@{ フォルダ = [string]$folder.Name; 受信日時 = $rsWhen; 差出人 = [string]$ci.SenderName; 件名 = [string]$ci.Subject; 結果 = ''; EntryID = $rsEntry; StoreID = $rsFolderStore; FolderPath = $rsFolderPath })
                    }
                    finally { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ci) } catch { } }
                }
            }
        }
    } catch {
        if (Test-OutlookDisconnected $_) { $rsFatal = 'Outlook との接続が切断されました（Outlook が終了した可能性があります）。' }
        else { $rsFatal = "処理が途中で停止しました: $($_.Exception.Message)" }
    }
    if ($rsFatal) { Stop-WatchReset ('※ ' + $rsFatal + ' Outlook を開いたまま、再度実行してください。') }
    if ($rsStop) { Stop-WatchReset $rsStop }
    if ($rsNone) {
        Write-Host $rsNone
        Remove-Item -LiteralPath $TempDir -Recurse -Force -ErrorAction SilentlyContinue
        exit 0
    }
    Write-Host ''
    Write-Host "コピー先 : $rsPlace" -ForegroundColor Cyan
    if ($rsTargets.Count -eq 0) {
        Write-Host 'リセット対象のメールはありません（「○月分」「リンクの請求書」「要確認」フォルダに、メールがありません）。何も変更していません。'
        Remove-Item -LiteralPath $TempDir -Recurse -Force -ErrorAction SilentlyContinue
        exit 0
    }
    foreach ($folder in $rsFolders) {
        $rsFp = [string]$folder.FolderPath
        $rsN = @($rsTargets | Where-Object { [string]$_.FolderPath -eq $rsFp }).Count
        if ($rsN -gt 0) { Write-Host ("  {0} : {1} 件" -f [string]$folder.Name, $rsN) -ForegroundColor Cyan }
    }
    Write-Host "上記フォルダ内のメール 合計 $($rsTargets.Count) 件を、コピー先のデータファイル（$copyMailbox）の「削除済みアイテム」へ移動します（そこから元に戻せます）。" -ForegroundColor Cyan
    Write-Host '（元のメール、担当者の控え、保存先のファイル、フォルダ自体は変更しません）'
    $rsShown = 0
    foreach ($t in $rsTargets) {
        if ($rsShown -ge 30) { Write-Host "    …（残り $($rsTargets.Count - 30) 件）"; break }
        $rsSubj = [string]$t.件名
        if ($rsSubj.Length -gt 36) { $rsSubj = $rsSubj.Substring(0, 36) + '…' }
        Write-Host ("    ・{0}｜{1} {2}「{3}」" -f [string]$t.フォルダ, [string]$t.受信日時, [string]$t.差出人, $rsSubj)
        $rsShown++
    }
    $rsAns = [string](Read-Host 'リセットを実行する場合は yes と入力して Enter を押してください（それ以外の入力では、何も変更しません）')
    if ($rsAns.Trim() -ne 'yes') {
        Write-Host 'リセットは行っていません。何も変更していません。'
        Remove-Item -LiteralPath $TempDir -Recurse -Force -ErrorAction SilentlyContinue
        exit 0
    }
    $rsOk = 0; $rsNg = 0; $rsI = 0
    foreach ($t in $rsTargets) {
        $rsI++
        Write-Progress -Activity 'コピーを削除済みアイテムへ移動中' -Status "$rsI / $($rsTargets.Count)" -PercentComplete (100 * $rsI / $rsTargets.Count)
        $rsItem = $null
        try {
            if ($t.StoreID) { $rsItem = $ns.GetItemFromID($t.EntryID, $t.StoreID) } else { $rsItem = $ns.GetItemFromID($t.EntryID) }
            # 念のため：今も、そのフォルダにあるメールだけを移す
            $rsNowPath = [string]$rsItem.Parent.FolderPath
            if ($rsItem.Class -ne 43 -or -not $rsNowPath -or -not [string]$t.FolderPath -or ($rsNowPath -ne [string]$t.FolderPath)) { throw '対象のフォルダにないため、移動していません' }
            $rsItem.Delete()
            $t.結果 = '削除済みアイテムへ移動'
            $rsOk++
        } catch {
            $t.結果 = '移動できませんでした：' + (Get-ErrorText $_)
            $rsNg++
            if (Test-OutlookDisconnected $_) { $rsFatal = 'Outlook との接続が切断されました（Outlook が終了した可能性があります）。'; break }
        } finally {
            if ($rsItem) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($rsItem) } catch { } }
        }
    }
    Write-Progress -Activity 'コピーを削除済みアイテムへ移動中' -Completed
    $rsCsv = Join-Path $logDir ("コピーのリセット_$stamp.csv")
    try { $rsTargets | Select-Object フォルダ, 受信日時, 差出人, 件名, 結果 | Export-Csv -LiteralPath $rsCsv -NoTypeInformation -Encoding UTF8 } catch { $rsCsv = '' }
    Write-Host ''
    Write-Host '================ コピーのリセット 結果 ================'
    if ($rsFatal) { Write-Host ('※ ' + $rsFatal + ' 処理が完了していません。Outlook を再起動のうえ、再度実行してください。') -ForegroundColor Red }
    Write-Host "削除済みアイテムへ移動 : $rsOk 件（コピー先のデータファイル「$copyMailbox」の「削除済みアイテム」にあります）" -ForegroundColor Green
    if ($rsNg -gt 0) { Write-Host "移動できなかったメール : $rsNg 件（一覧の「結果」の列をご確認ください）" -ForegroundColor Red }
    $rsRest = $rsTargets.Count - $rsOk - $rsNg
    if ($rsRest -gt 0) { Write-Host "未処理のまま           : $rsRest 件" -ForegroundColor Red }
    if ($rsCsv) { Write-Host "一覧 : $rsCsv" }
    if ($rsOk -gt 0) { Write-Host '次に「未処理チェック.bat」を実行すると、移動したメールは、再びコピーの対象になります。' }
    Write-Host '結果画面の「確認済み」の記録は、変更していません（解除する場合は、結果画面の「すべてのメール」で確認済みを表示し、「確認済みを一括解除」を押してください）。'
    Remove-Item -LiteralPath $TempDir -Recurse -Force -ErrorAction SilentlyContinue
    if ($rsFatal -or $rsNg -gt 0) { exit 1 }
    exit 0
}

if ($Reset) {
    # =======================================================================
    # リセット：このツールがコピーしたメールと、格納したファイルを取り除いて、最初からやり直せるようにする
    #   ・さわるのは、コピー先の「○月分」フォルダの中のメールと、格納先の 年\月 フォルダの中のファイルだけ
    #   ・元のメール（受信トレイ側）や、ほかのフォルダのメール・ファイルには、一切さわらない（開きもしない）
    #   ・メールは Outlook の「削除済みアイテム」へ移す。ファイルは消さずに、取り出し用のフォルダへ移す（どちらも元に戻せる）
    #   ・Reset.AllItems が false（初期値）：しるしの分類項目が付いたコピーと、そのコピーの添付と中身が同じファイルだけ
    #   ・Reset.AllItems が true（テスト専用の場所のとき）：○月分フォルダのメールすべてと、年\月 フォルダのファイルすべて
    # =======================================================================
    $resetAll = $false
    if ($null -ne $Config.Reset -and $null -ne $Config.Reset.AllItems) { $resetAll = [bool]$Config.Reset.AllItems }
    $sameStore = (-not [string]$Olk.CopyMailbox)
    if (-not $sameStore) {
        # コピー先のデータファイルが、調べるメールボックスと同じ名前なら、同じ場所とみなす
        $mainName = $mailbox
        if (-not $mainName) { try { $mainName = [string]$ns.DefaultStore.DisplayName } catch { $mainName = '' } }
        if ((ConvertTo-MatchText ([string]$Olk.CopyMailbox)) -eq (ConvertTo-MatchText $mainName)) { $sameStore = $true }
    }
    if ($resetAll -and $sameStore) {
        Write-Host '※ コピー先が、調べるメールボックスと同じ場所にあるため、「すべて取り除く」設定（Reset.AllItems）は使いません。' -ForegroundColor Yellow
        Write-Host '   しるしの分類項目が付いたコピーだけを対象にします。' -ForegroundColor Yellow
        $resetAll = $false
    }
    if (-not [string]$Olk.CopyRoot) { Write-Host 'config.json の Outlook.CopyRoot（コピー先）が空のため、リセットできません。何も変更せずに終了します。' -ForegroundColor Red; exit 1 }
    if (-not $resetAll -and -not $markCategory) { Write-Host 'config.json の Outlook.MarkCategory（しるしの分類項目）が空のため、このツールのコピーを見分けられません。何も変更せずに終了します。' -ForegroundColor Red; exit 1 }

    # フォルダ名の決まり（{M}月分 など）を、名前の照合用の形にする
    function ConvertTo-NamePattern {
        param([string]$Template)
        $p = [regex]::Escape($Template)
        $p = $p.Replace('\{yyyy}', '\d{4}').Replace('\{MM}', '\d{2}').Replace('\{M}', '\d{1,2}')
        return '^' + $p + '$'
    }

    # --- コピー先（Outlook）---
    $copyMailbox = [string]$Olk.CopyMailbox
    if (-not $copyMailbox) { $copyMailbox = $mailbox }
    if ([string]$Olk.CopyMailbox) {
        $storeOk = $false
        $want = ConvertTo-MatchText $copyMailbox
        try {
            foreach ($top in $ns.Folders) {
                if ((ConvertTo-MatchText ([string]$top.Name)) -eq $want) { $copyMailbox = [string]$top.Name; $storeOk = $true; break }
            }
        } catch { }
        if (-not $storeOk) {
            Write-Host "コピー先の「$copyMailbox」が Outlook に見つかりません。何も変更せずに終了します。" -ForegroundColor Red
            exit 1
        }
    }
    $copyLabel = [string]$Olk.CopyRoot
    if ([string]$Olk.CopyMailbox) { $copyLabel = $copyMailbox + '\' + [string]$Olk.CopyRoot }
    $copyRoot = $null
    try { $copyRoot = Get-OutlookFolderByPath $ns $copyMailbox ([string]$Olk.CopyRoot) $false } catch { $copyRoot = $null }
    $folderPat = ConvertTo-NamePattern ([string]$Olk.CopyFolderName)
    if (-not (Test-Path -LiteralPath $TempDir)) { New-Item -ItemType Directory -Path $TempDir -Force | Out-Null }

    $targets = New-Object System.Collections.Generic.List[object]
    $keepMails = 0
    $hashes = @{}
    try {
        $monthFolders = @()
        if ($copyRoot) { foreach ($sub in $copyRoot.Folders) { if ([string]$sub.Name -match $folderPat) { $monthFolders += $sub } } }
        foreach ($folder in $monthFolders) {
            $folderPath = [string]$folder.FolderPath
            $folderStore = [string]$folder.StoreID
            Write-Host ('コピー先を確認中: ' + $copyLabel + '\' + [string]$folder.Name)
            foreach ($ci in $folder.Items) {
                try {
                    if ($ci.Class -ne 43) { continue }
                    $count++
                    if (($count % 25) -eq 0) { Write-Progress -Activity 'コピー先のメールを確認中' -Status "$count 件目" }
                    $cats = @(Get-CategoryList ([string]$ci.Categories))
                    $marked = ($markCategory -and ($cats -contains $markCategory))
                    if (-not $resetAll -and -not $marked) { $keepMails++; continue }
                    $recv = ''
                    try { $recv = ([datetime]$ci.ReceivedTime).ToString('yyyy/MM/dd HH:mm') } catch { }
                    $targets.Add([pscustomobject]@{
                        判定 = 'メールを取り除く'; 場所 = ($copyLabel + '\' + [string]$folder.Name); 名前 = [string]$ci.Subject; 受信日時 = $recv; 差出人 = [string]$ci.SenderName
                        分類項目 = ($cats -join ', '); 結果 = ''; Kind = 'mail'; EntryID = [string]$ci.EntryID; StoreID = $folderStore; FolderPath = $folderPath; Path = ''; Rel = ''
                    })
                    # このコピーの添付の「指紋」を控える（格納先のファイルのうち、中身が同じものを見つけるため）
                    if (-not $resetAll) {
                        foreach ($att in $ci.Attachments) {
                            try {
                                $name = [string]$att.FileName
                                $ext = [IO.Path]::GetExtension($name).ToLower()
                                if ($ext -ne '.pdf' -and $ext -ne '.zip' -and ($ImageExts -notcontains $ext)) { continue }
                                $tmp = Join-Path $TempDir ([Guid]::NewGuid().ToString('N') + '_' + (Get-SafeFileName $name))
                                $att.SaveAsFile($tmp)
                                if ($ext -eq '.zip') {
                                    $zr = Expand-ZipAttachment $tmp $name
                                    foreach ($zf in @($zr.Files)) {
                                        try { $hashes[(Get-FileSha256 $zf.Temp)] = $true } catch { }
                                        Remove-Item -LiteralPath $zf.Temp -Force -ErrorAction SilentlyContinue
                                    }
                                } else {
                                    try { $hashes[(Get-FileSha256 $tmp)] = $true } catch { }
                                }
                                Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
                            }
                            catch { }
                            finally { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($att) } catch { } }
                        }
                    }
                }
                catch { if (Test-OutlookDisconnected $_) { throw } }
                finally { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ci) } catch { } }
            }
        }
    }
    catch {
        if (Test-OutlookDisconnected $_) { $fatal = 'Outlook との接続が切断されました（Outlook が終了した可能性があります）。' }
        else { $fatal = "処理が途中で停止しました: $($_.Exception.Message)" }
    }
    Write-Progress -Activity 'コピー先のメールを確認中' -Completed
    if ($fatal) { Write-Host $fatal -ForegroundColor Red; Write-Host '何も変更せずに終了します。'; exit 1 }
    $mailCount = $targets.Count
    # コピー先の中でも、○月分以外のフォルダにあるものは対象にしない（数だけ数える）
    $otherMails = 0
    if ($copyRoot) {
        try {
            $monthPaths = @($monthFolders | ForEach-Object { [string]$_.FolderPath })
            foreach ($f2 in (Get-AllFolders $copyRoot $true)) {
                if ($monthPaths -contains [string]$f2.FolderPath) { continue }
                try { $otherMails += [int]$f2.Items.Count } catch { }
            }
        } catch { }
    }

    # --- 格納先（フォルダ）---
    $storageRoot = Resolve-LocalPath ([string]$Sto.Root)
    if (-not (Test-Path -LiteralPath $storageRoot -PathType Container)) {
        $found = ''
        $parentDir = Split-Path -Parent $storageRoot
        if ($parentDir -and (Test-Path -LiteralPath $parentDir -PathType Container)) {
            $want = ConvertTo-MatchText (Split-Path -Leaf $storageRoot)
            $hit = Get-ChildItem -LiteralPath $parentDir -Directory -ErrorAction SilentlyContinue | Where-Object { (ConvertTo-MatchText $_.Name) -eq $want } | Select-Object -First 1
            if ($hit) { $found = $hit.FullName }
        }
        $storageRoot = $found
    }
    $keepFiles = 0
    if ($storageRoot) {
        Write-Host ('格納先を確認中: ' + $storageRoot)
        $yearPat  = ConvertTo-NamePattern ([string]$Sto.YearFolder)
        $monthPat = ConvertTo-NamePattern ([string]$Sto.MonthFolder)
        foreach ($yd in @(Get-ChildItem -LiteralPath $storageRoot -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match $yearPat })) {
            foreach ($md in @(Get-ChildItem -LiteralPath $yd.FullName -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match $monthPat })) {
                # 月のフォルダの直下と、その中の「差し替え前」フォルダ（再送・訂正版と入れ替えた古いファイル）
                $resetDirs = @([pscustomobject]@{ Dir = $md.FullName; Rel = (Join-Path $yd.Name $md.Name) })
                $replacedDir = Join-Path $md.FullName $ReplacedFolderName
                if (Test-Path -LiteralPath $replacedDir -PathType Container) { $resetDirs += [pscustomobject]@{ Dir = $replacedDir; Rel = (Join-Path (Join-Path $yd.Name $md.Name) $ReplacedFolderName) } }
                foreach ($rd in $resetDirs) {
                    foreach ($f in @(Get-ChildItem -LiteralPath $rd.Dir -File -ErrorAction SilentlyContinue)) {
                        $isTarget = $resetAll
                        if (-not $isTarget) { try { $isTarget = $hashes.ContainsKey((Get-FileSha256 $f.FullName)) } catch { $isTarget = $false } }
                        if (-not $isTarget) { $keepFiles++; continue }
                        $targets.Add([pscustomobject]@{
                            判定 = 'ファイルを取り出す'; 場所 = $rd.Dir; 名前 = $f.Name; 受信日時 = ''; 差出人 = ''
                            分類項目 = ''; 結果 = ''; Kind = 'file'; EntryID = ''; StoreID = ''; FolderPath = ''; Path = $f.FullName; Rel = $rd.Rel
                        })
                    }
                }
            }
        }
    } else {
        Write-Host ('※ 格納先のフォルダが見つからないため、ファイルは対象にしません: ' + (Resolve-LocalPath ([string]$Sto.Root))) -ForegroundColor Yellow
    }
    $fileCount = $targets.Count - $mailCount

    $rcols = @('判定', '場所', '名前', '受信日時', '差出人', '分類項目', '結果')
    $htmlPath = Join-Path $logDir ("リセット_$stamp.html")
    $csvPath  = Join-Path $logDir ("リセット_$stamp.csv")
    Write-Host ''
    Write-Host '================ リセットの予定 ================'
    if ($resetAll) { Write-Host '対象の決め方        : テスト専用の場所として、○月分フォルダのメールすべてと、年\月 フォルダのファイルすべて（Reset.AllItems）' }
    else { Write-Host "対象の決め方        : 分類「$markCategory」が付いたコピーと、そのコピーの添付と中身が同じファイルだけ" }
    Write-Host "コピー先（Outlook） : $copyLabel\○月分"
    Write-Host "  取り除くメール    : $mailCount 件（Outlook の「削除済みアイテム」へ移します）"
    if (-not $resetAll) { Write-Host "  残すメール        : $keepMails 件（分類「$markCategory」が付いていないため、さわりません）" }
    if (-not $resetAll -and -not $addMark) { Write-Host '  ※ 今は、処理したメールに分類項目を付けない設定です。この設定でコピーしたメールは、見分けられないので、さわりません。' -ForegroundColor Yellow }
    if ($otherMails -gt 0) { Write-Host "  ほかのフォルダ    : $otherMails 件（コピー先の中でも、○月分以外のフォルダにあるものは、さわりません）" }
    if (-not $copyRoot) { Write-Host '  ※ コピー先のフォルダが見つかりません（まだ1通もコピーしていない場合は、このままで大丈夫です）' -ForegroundColor Yellow }
    Write-Host "格納先（フォルダ）  : $storageRoot"
    Write-Host "  取り出すファイル  : $fileCount 件（消さずに、取り出し用のフォルダへ移します）"
    if (-not $resetAll) { Write-Host "  残すファイル      : $keepFiles 件（このツールのコピーの添付と同じ中身ではないため、さわりません）" }
    Write-Host '元のメール（受信トレイ側）や、ほかのフォルダのメール・ファイルには、一切さわりません。'
    if ($targets.Count -eq 0) {
        Write-Host ''
        Write-Host '取り除くものはありません。何も変更せずに終了します。'
        exit 0
    }
    Write-Report $targets $htmlPath $csvPath 'リセット：予定の一覧' "取り除くメール $mailCount 件、取り出すファイル $fileCount 件です。まだ何も変更していません。" $rcols
    try { Start-Process -FilePath $htmlPath } catch { }
    Write-Host "予定の一覧          : $htmlPath"
    Write-Host ("かかった時間        : " + (Format-Elapsed (Get-ElapsedSeconds)) + "（調べ終わるまで）")
    Write-Host ''
    $answer = Read-Host '実行する場合は reset と入力して Enter（それ以外は何もせず終了）'
    if ($answer -ne 'reset') { Write-Host '何も変更せずに終了しました。'; exit 0 }
    $runStart = Get-Date

    $backupRoot = ''
    if ($fileCount -gt 0) { $backupRoot = Join-Path (Join-Path $storageRoot '_リセットで取り出したファイル') $stamp }
    $i = 0
    foreach ($r in $targets) {
        $i++
        Write-Progress -Activity '実行中' -Status "$i / $($targets.Count)" -PercentComplete (100 * $i / $targets.Count)
        try {
            if ($r.Kind -eq 'mail') {
                $mail = $ns.GetItemFromID($r.EntryID, $r.StoreID)
                try {
                    # 念のため、取り除く直前にもう一度確かめる：コピー先の○月分フォルダにあること（しるしで見分けるときは、しるしがあること）
                    $pf = ''
                    try { $parent = $mail.Parent; $pf = [string]$parent.FolderPath; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($parent) } catch { }
                    if ($pf -ne $r.FolderPath) { $r.結果 = 'そのまま（確認のあとで場所が変わっていたため、さわっていません）' }
                    elseif (-not $resetAll -and (@(Get-CategoryList ([string]$mail.Categories)) -notcontains $markCategory)) { $r.結果 = 'そのまま（しるしの分類項目がなくなっていたため、さわっていません）' }
                    else { $mail.Delete(); $r.結果 = '完了（削除済みアイテムへ移した）' }
                } finally { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) } catch { } }
            } else {
                if (-not (Test-Path -LiteralPath $r.Path -PathType Leaf)) { $r.結果 = 'そのまま（ファイルが見つかりません）' }
                else {
                    $destDir = Join-Path $backupRoot $r.Rel
                    if (-not (Test-Path -LiteralPath $destDir)) { New-Item -ItemType Directory -Path $destDir -Force | Out-Null }
                    Move-Item -LiteralPath $r.Path -Destination (Get-FreeFilePath $destDir $r.名前)
                    $r.結果 = '完了（取り出し用のフォルダへ移した）'
                }
            }
        }
        catch { $r.結果 = 'エラー：' + $_.Exception.Message }
    }
    Write-Progress -Activity '実行中' -Completed
    $okCount = @($targets | Where-Object { $_.結果 -like '完了*' }).Count
    $ngCount = @($targets | Where-Object { $_.結果 -like 'エラー*' }).Count
    $skCount = @($targets | Where-Object { $_.結果 -like 'そのまま*' }).Count
    $note = "完了 $okCount 件、エラー $ngCount 件、そのまま $skCount 件。"
    if ($backupRoot) { $note += "取り出したファイルの場所：$backupRoot" }
    Write-Report $targets $htmlPath $csvPath 'リセット：実行結果' $note $rcols
    Write-Host ''
    Write-Host '================ 結果 ================'
    Write-Host "完了     : $okCount 件" -ForegroundColor Green
    if ($skCount -gt 0) { Write-Host "そのまま : $skCount 件（一覧の「結果」を見てください）" -ForegroundColor Yellow }
    if ($ngCount -gt 0) { Write-Host "エラー   : $ngCount 件（一覧の「結果」を見てください）" -ForegroundColor Red }
    Write-Host 'メールは、コピー先のデータファイルの「削除済みアイテム」にあります（戻したいときは、そこから元のフォルダへ移してください）。'
    if ($backupRoot) { Write-Host "ファイルは、ここに移してあります（いらなければ、このフォルダごと消して大丈夫です）: $backupRoot" }
    Write-Host "結果の一覧 : $htmlPath"
    Write-Host ("かかった時間 : 実行に " + (Format-Elapsed ((Get-Date) - $runStart).TotalSeconds))
    try { Start-Process -FilePath $htmlPath } catch { }
    Remove-Item -LiteralPath $TempDir -Recurse -Force -ErrorAction SilentlyContinue
    exit 0
}

if ($Unmark) {
    # =======================================================================
    # 分類を外す：以前の実行で元のメール（コピー元）に付いた、しるしの分類項目を外す。ほかの分類項目は残す
    # =======================================================================
    if (-not $markCategory) { Write-Host 'config.json の Outlook.MarkCategory が空のため、外す分類項目がありません。'; exit 0 }
    $months = [int]$Config.Check.MonthsBack
    if ($months -le 0) { $months = 6 }
    $since  = (Get-Date).Date.AddMonths(0 - $months)
    $filter = "[ReceivedTime] >= '" + $since.ToString('g') + "'"
    $seen = @{}
    try {
        # ツールのコピー先が同じメールボックスの中にあるときは、そこは調べない（コピーのしるしは残す）
        $excludePaths = @()
        if (-not [string]$Olk.CopyMailbox) {
            $ef = Get-OutlookFolderByPath $ns $mailbox ([string]$Olk.CopyRoot) $false
            if ($ef) { $excludePaths += [string]$ef.FolderPath }
        }
        # 調べる場所：検索フォルダーと、設定のフォルダ（中のフォルダも含む）
        $places = @()
        $sfName = [string]$Olk.SearchFolderName
        if ($sfName) { $sf = Find-SearchFolder $ns $mailbox $sfName; if ($sf) { $places += $sf } }
        foreach ($fp in @($Olk.Folders)) {
            $fd = Get-OutlookFolderByPath $ns $mailbox ([string]$fp) $false
            if ($fd) { $places += @(Get-AllFolders $fd $true) }
        }
        if ($places.Count -eq 0) { throw '調べるフォルダが見つかりません（config.json の Outlook の設定を確認してください）。' }
        foreach ($place in $places) {
            $placePath = ''
            try { $placePath = [string]$place.FolderPath } catch { }
            Write-Host ('メールを確認中: ' + $placePath)
            try { $items = $place.Items.Restrict($filter) } catch { $items = $place.Items }
            foreach ($mail in $items) {
                try {
                    if ($mail.Class -ne 43) { continue }
                    $count++
                    if (($count % 50) -eq 0) { Write-Progress -Activity 'メールを確認中' -Status "$count 件目" }
                    $cats = @(Get-CategoryList ([string]$mail.Categories))
                    if ($cats -notcontains $markCategory) { continue }
                    $eid = [string]$mail.EntryID
                    if ($seen.ContainsKey($eid)) { continue }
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
                    $seen[$eid] = $true
                    $r = New-Row
                    $r.判定 = '分類を外す'
                    $r.受信日時 = ([datetime]$mail.ReceivedTime).ToString('yyyy/MM/dd HH:mm'); $r.差出人 = [string]$mail.SenderName; $r.件名 = [string]$mail.Subject
                    $r.フォルダ = $mailFolder; $r.分類項目 = ($cats -join ', '); $r.EntryID = $eid; $r.StoreID = $mailStore
                    $rows.Add($r)
                }
                catch { if (Test-OutlookDisconnected $_) { throw } }
                finally {
                    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) } catch { }
                    if (($count % 200) -eq 0) { [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
                }
            }
        }
    }
    catch {
        if (Test-OutlookDisconnected $_) { $fatal = 'Outlook との接続が切断されました（Outlook が終了した可能性があります）。' }
        else { $fatal = "処理が途中で停止しました: $($_.Exception.Message)" }
    }
    Write-Progress -Activity 'メールを確認中' -Completed
    if ($fatal) { Write-Host $fatal -ForegroundColor Red; Write-Host '何も変更せずに終了します。'; exit 1 }

    $ucols = @('判定', '受信日時', '差出人', '件名', 'フォルダ', '分類項目', '結果')
    $htmlPath = Join-Path $logDir ("分類を外す_$stamp.html")
    $csvPath  = Join-Path $logDir ("分類を外す_$stamp.csv")
    Write-Host ''
    Write-Host "調べたメール : $count 件（$($since.ToString('yyyy/MM/dd')) 以降に受信）"
    Write-Host "分類「$markCategory」が付いているメール : $($rows.Count) 件"
    if ($rows.Count -eq 0) {
        Write-Host '外すメールはありません。何も変更せずに終了します。'
        exit 0
    }
    Write-Report $rows $htmlPath $csvPath '分類を外す：予定の一覧' "分類「$markCategory」が付いているメール $($rows.Count) 件です。まだ何も変更していません。" $ucols
    try { Start-Process -FilePath $htmlPath } catch { }
    Write-Host "一覧 : $htmlPath"
    Write-Host ("かかった時間 : " + (Format-Elapsed (Get-ElapsedSeconds)))
    Write-Host ''
    Write-Host "この $($rows.Count) 件のメールから、分類「$markCategory」だけを外します（ほかの分類項目は残します）。"
    Write-Host "分類項目の一覧（色を決める一覧）にも「$markCategory」があれば、そこからも消します。"
    $answer = Read-Host '実行する場合は yes と入力して Enter（それ以外は何もせず終了）'
    if ($answer -ne 'yes') { Write-Host '何も変更せずに終了しました。'; exit 0 }
    $runStart = Get-Date
    $i = 0
    foreach ($r in $rows) {
        $i++
        Write-Progress -Activity '実行中' -Status "$i / $($rows.Count)" -PercentComplete (100 * $i / $rows.Count)
        try {
            if ($r.StoreID) { $mail = $ns.GetItemFromID($r.EntryID, $r.StoreID) } else { $mail = $ns.GetItemFromID($r.EntryID) }
            $left = @(Get-CategoryList ([string]$mail.Categories) | Where-Object { $_ -ne $markCategory })
            $mail.Categories = ($left -join ', ')
            $mail.Save()
            $r.結果 = '完了（分類を外した）'
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) } catch { }
        }
        catch { $r.結果 = 'エラー：' + $_.Exception.Message }
    }
    Write-Progress -Activity '実行中' -Completed
    $listNote = ''
    try { if ($ns.Categories.Item($markCategory)) { $ns.Categories.Remove($markCategory); $listNote = "分類項目の一覧からも「$markCategory」を消しました。" } } catch { }
    $okCount = @($rows | Where-Object { $_.結果 -like '完了*' }).Count
    $ngCount = @($rows | Where-Object { $_.結果 -like 'エラー*' }).Count
    Write-Report $rows $htmlPath $csvPath '分類を外す：実行結果' "分類「$markCategory」を外しました。完了 $okCount 件、エラー $ngCount 件。$listNote" $ucols
    Write-Host ''
    Write-Host '================ 結果 ================'
    Write-Host "完了   : $okCount 件" -ForegroundColor Green
    if ($ngCount -gt 0) { Write-Host "エラー : $ngCount 件（一覧の「結果」を見てください）" -ForegroundColor Red }
    if ($listNote) { Write-Host $listNote }
    Write-Host "結果の一覧 : $htmlPath"
    Write-Host ("かかった時間 : 実行に " + (Format-Elapsed ((Get-Date) - $runStart).TotalSeconds))
    try { Start-Process -FilePath $htmlPath } catch { }
    exit 0
}

if ($Check) {
    # =======================================================================
    # 答え合わせ：人がすでに処理したメール（控えのフォルダ）を同じ判定に通す。何も変更しない
    # =======================================================================
    $months = [int]$Config.Check.MonthsBack
    if ($months -le 0) { $months = 6 }
    $since = (Get-Date).Date.AddMonths(0 - $months)
    try {
        $checkRoot = Get-OutlookFolderByPath $ns $mailbox ([string]$Config.Check.Folder) $false
        if (-not $checkRoot) { throw "答え合わせのフォルダが見つかりません: $($Config.Check.Folder)" }
        foreach ($folder in (Get-AllFolders $checkRoot $true)) {
            Write-Host ('メールを確認中: ' + $folder.FolderPath)
            try { $items = $folder.Items.Restrict("[ReceivedTime] >= '" + $since.ToString('g') + "'") } catch { $items = $folder.Items }
            foreach ($mail in $items) {
                try {
                    if ($mail.Class -ne 43) { continue }
                    $received = [datetime]$mail.ReceivedTime
                    if ($received -lt $since) { continue }
                    $count++
                    $row = Get-MailJudgement $mail $received '' $true
                    $row.フォルダ = [string]$folder.Name
                    Clear-RowTemps $row
                    foreach ($t in @($row.Files)) { if ($t.Temp) { Remove-Item -LiteralPath $t.Temp -Force -ErrorAction SilentlyContinue } }
                    $rows.Add($row)
                }
                catch {
                    if (Test-OutlookDisconnected $_) { throw }
                    $er = New-Row
                    try { $er.受信日時 = ([datetime]$mail.ReceivedTime).ToString('yyyy/MM/dd HH:mm'); $er.差出人 = [string]$mail.SenderName; $er.件名 = [string]$mail.Subject } catch { }
                    $er.判定 = 'エラー'; $er.理由 = "確認中にエラー：$($_.Exception.Message)"; $er.フォルダ = [string]$folder.Name
                    $rows.Add($er)
                }
                finally { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) } catch { } }
            }
        }
    }
    catch {
        if (Test-OutlookDisconnected $_) { $fatal = 'Outlook との接続が切断されました（Outlook が終了した可能性があります）。' }
        else { $fatal = "処理が途中で停止しました: $($_.Exception.Message)" }
    }

    foreach ($dr in $rows) { if ($dr.判定 -eq '処理する') { try { Set-DistinctNames $dr } catch { } } }
    $order  = @{ '対象外' = 0; 'エラー' = 1; '手作業で確認' = 2; '要確認（リンク）' = 3; '要確認' = 4; 'スキップ' = 5; '処理する' = 6 }
    $sorted = @($rows | Sort-Object @{ Expression = { $order[[string]$_.判定] } }, @{ Expression = { $_.受信日時 }; Descending = $true })
    $htmlPath = Join-Path $logDir ("答え合わせ_$stamp.html")
    $csvPath  = Join-Path $logDir ("答え合わせ_$stamp.csv")
    $cnt = @{}
    foreach ($k in $order.Keys) { $cnt[$k] = @($sorted | Where-Object { $_.判定 -eq $k }).Count }
    foreach ($dr in $rows) { if ($dr.フォルダ) { $dr.人の処理 = "済み（控え「$($dr.フォルダ)」）" } else { $dr.人の処理 = '済み（控え）' } }
    $note = "この一覧は、全部、人がもう処理したメールです（人の控えのフォルダにある $($sorted.Count) 件）。それを、このツールの判定に通した結果です（何も変更していません）。" +
            '人がまだ処理していないメールは、この一覧には出ません（「照合.bat」か「請求メール処理.bat」の一覧で、「人の処理」が「まだ」のメールを見てください）。' +
            "処理する $($cnt['処理する'])／要確認 $($cnt['要確認'])／要確認（リンク） $($cnt['要確認（リンク）'])／手作業で確認 $($cnt['手作業で確認'])／スキップ $($cnt['スキップ'])／対象外 $($cnt['対象外'])。" +
            '「対象外」が、このツールでは取りこぼすメールです。'
    if ($fatal) { $note = "$fatal ここまでの分です。" + $note }
    Write-Report $sorted $htmlPath $csvPath '答え合わせ：処理済みのメールを、このツールはどう判定するか' $note @('人の処理', '判定', '理由', 'フォルダ', '受信日時', '差出人', '件名', '分類項目', 'フラグ', '添付ファイル', '見出し', '請求日', '格納するファイル名' | Where-Object { $UseTitle -or $_ -ne '見出し' })

    Write-Host ''
    Write-Host '================ 答え合わせ ================'
    Write-Host "人が処理済みのメール : $($sorted.Count) 件"
    Write-Host "  処理する           : $($cnt['処理する']) 件（自動で処理できる）" -ForegroundColor Green
    Write-Host "  要確認             : $($cnt['要確認']) 件（一覧に出るが、人が判断）"
    Write-Host "  要確認（リンク）   : $($cnt['要確認（リンク）']) 件"
    Write-Host "  手作業で確認       : $($cnt['手作業で確認']) 件（パスワード付きZIPなど）"
    Write-Host "  スキップ           : $($cnt['スキップ']) 件"
    Write-Host "  対象外             : $($cnt['対象外']) 件（このツールでは取りこぼす）" -ForegroundColor Yellow
    if ($cnt['エラー'] -gt 0) { Write-Host "  エラー             : $($cnt['エラー']) 件" -ForegroundColor Red }
    if ($script:OcrMissing) { Write-Host ("※ 文字認識が使えないため、添付の中身は確認できていません: " + $script:OcrNote) -ForegroundColor Yellow }
    if ($fatal) { Write-Host "※ $fatal" -ForegroundColor Red }
    Write-Host "一覧 : $htmlPath"
    Write-Host ("かかった時間 : " + (Format-Elapsed (Get-ElapsedSeconds)))
    try { Start-Process -FilePath $htmlPath } catch { }
}
else {
    # =======================================================================
    # 通常：過去のメールを判定し、予定の一覧を見せてから、コピー・格納・分類を行う
    # =======================================================================
    if (-not $Compare -or $Watch) {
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
    # しるしの分類項目を、コピー元（受信トレイ側の本物のメール）にも付けるか。false（初期値）ならコピー先にだけ付ける
    $markOriginal = $false
    if ($addMark -and $null -ne $Olk.MarkOriginal) { $markOriginal = [bool]$Olk.MarkOriginal }
    $copyLabel = [string]$Olk.CopyRoot
    if ([string]$Olk.CopyMailbox) { $copyLabel = $copyMailbox + '\' + [string]$Olk.CopyRoot }

    }
    if (-not $Compare) {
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
    }

    # 保存もれの確認：人の保存先のフォルダの場所（設定になければ、ここで聞く。前に入れた場所は覚えておく）
    $scRoot = ''
    $watchStore = $true
    try { if ($Config.Watch -and ($Config.Watch.PSObject.Properties.Name -contains 'CheckStorage')) { $watchStore = [bool]$Config.Watch.CheckStorage } } catch { }
    if ($Watch -and -not $StoreCheck) {
        # 未処理チェック：保存先の場所が、設定（Check.StorageFolder）か、前に入れた場所でわかるときだけ、保存もれも調べる（聞かない）
        if ($watchStore) {
            try { $scRoot = [string]$Config.Check.StorageFolder } catch { $scRoot = '' }
            if ($scRoot) { $scRoot = Resolve-LocalPath $scRoot }
            else {
                try {
                    $scMemo = Join-Path (Split-Path -Parent $CacheDir) '保存先の場所.txt'
                    if (Test-Path -LiteralPath $scMemo) { $scRoot = ([string][IO.File]::ReadAllText($scMemo, [Text.Encoding]::UTF8)).Trim() }
                } catch { $scRoot = '' }
            }
            if ($scRoot -and -not (Test-Path -LiteralPath $scRoot -PathType Container)) {
                Write-Host "保存先のフォルダが見つからないので、保存もれは調べません: $scRoot" -ForegroundColor Yellow
                $scRoot = ''
            }
        }
    }
    if ($StoreCheck) {
        try { $scRoot = [string]$Config.Check.StorageFolder } catch { $scRoot = '' }
        if ($scRoot) { $scRoot = Resolve-LocalPath $scRoot }
        $scMemo = ''
        try { $scMemo = Join-Path (Split-Path -Parent $CacheDir) '保存先の場所.txt' } catch { $scMemo = '' }
        if (-not $scRoot) {
            $scLast = ''
            try { if ($scMemo -and (Test-Path -LiteralPath $scMemo)) { $scLast = ([string][IO.File]::ReadAllText($scMemo, [Text.Encoding]::UTF8)).Trim() } } catch { $scLast = '' }
            Write-Host ''
            Write-Host '人が請求書の PDF を保存しているフォルダの場所を、貼り付けて Enter を押してください。' -ForegroundColor Cyan
            Write-Host '  （年や月のフォルダが入っている、いちばん上のフォルダ。中のファイルは読むだけで、何も変えません）'
            if ($scLast) { Write-Host "  前回の場所 : $scLast" ; Write-Host '  （前回と同じでよければ、何も入れずに Enter）' }
            $scIn = ([string](Read-Host '場所')).Trim().Trim('"').Trim()
            if (-not $scIn) { $scIn = $scLast }
            $scRoot = $scIn
        }
        if (-not $scRoot -or -not (Test-Path -LiteralPath $scRoot -PathType Container)) {
            Write-Host "保存先のフォルダが見つかりません: $scRoot" -ForegroundColor Red
            Write-Host 'ドライブがつながっているか、場所が合っているかを確認してください。何も変更せずに終了します。' -ForegroundColor Red
            exit 1
        }
        try { if ($scMemo) { [IO.File]::WriteAllText($scMemo, $scRoot, (New-Object System.Text.UTF8Encoding($false))) } } catch { }
    }

    $months = [int]$Olk.MonthsBack
    if ($Compare) { $months = [int]$Config.Compare.MonthsBack }
    if ($Watch) { try { if ($Config.Watch -and $Config.Watch.MonthsBack) { $months = [int]$Config.Watch.MonthsBack } } catch { } }
    if ($months -le 0) { $months = 1 }
    $human = @{}                                                   # 人が処理したメール（識別番号 → 内容）
    $humanKnown = $false                                           # ふつうの実行で、人の控えのフォルダを読めたか
    $allRows = New-Object System.Collections.Generic.List[object]   # 照合用：ツールが判定した全メール
    $since  = (Get-Date).Date.AddMonths(0 - $months)
    $filter = "[ReceivedTime] >= '" + $since.ToString('g') + "'"

    try {
        # 調べない場所（コピー先や、人がコピーした控えのフォルダ）
        $excludePaths = @()
        foreach ($p in @($Olk.ExcludeRoots)) {
            if (-not $p) { continue }
            $ef = Get-OutlookFolderByPath $ns $mailbox ([string]$p) $false
            if ($ef) { $excludePaths += [string]$ef.FolderPath }
        }
        $ef = Get-OutlookFolderByPath $ns $copyMailbox ([string]$Olk.CopyRoot) $false
        if ($ef) { $excludePaths += [string]$ef.FolderPath }

        # コピー先にすでにあるメール（二重にコピーしないため）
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

        # 人が処理したメール（控えのフォルダ）を、識別番号（Message-ID）ごとに控える（読むだけ）
        #   照合：これと突き合わせる。ふつうの実行：一覧の「人の処理」の列に出すだけで、判定には使わない
        if ($Compare) {
            $human = Read-HumanCopies $ns $mailbox $since $true
            Write-Host "担当者が処理済みのメール（$($since.ToString('yyyy/MM/dd')) 以降に受信）: $($human.Count) 件"
        } else {
            try {
                $hc = Read-HumanCopies $ns $mailbox $since.AddDays(-1) $false
                if ($null -ne $hc) { $human = $hc; $humanKnown = $true }
            } catch { $humanKnown = $false }
        }

        # 調べるメール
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
            Write-Host ('メールを確認しています: ' + $src.Label + '（' + $since.ToString('yyyy/MM/dd') + ' 以降）')
            try { $items = $src.Folder.Items.Restrict($filter) } catch { $items = $src.Folder.Items }
            $newFirst = $false
            try { $items.Sort('[ReceivedTime]', $true); $newFirst = $true } catch { }
            foreach ($mail in $items) {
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

                    $row = Get-MailJudgement $mail $received $mailStore ([bool]$Compare)
                    Clear-RowTemps $row
                    if ($Compare) {
                        foreach ($t in @($row.Files)) { if ($t.Temp) { Remove-Item -LiteralPath $t.Temp -Force -ErrorAction SilentlyContinue } }
                        $allRows.Add($row)
                    }
                    elseif ($row.Listed) { $rows.Add($row) } else { $hidden++ }
                }
                catch {
                    if (Test-OutlookDisconnected $_) { throw }
                    $er = New-Row
                    try { $er.受信日時 = ([datetime]$mail.ReceivedTime).ToString('yyyy/MM/dd HH:mm'); $er.差出人 = [string]$mail.SenderName; $er.件名 = [string]$mail.Subject } catch { }
                    $er.判定 = 'エラー'; $er.理由 = "確認中にエラー：$(Get-ErrorText $_)"
                    if ($Compare) {
                        # 照合・未処理チェック：エラーになったメールも、一覧に出す（請求書かどうかを、ツールが確かめられなかったメール）
                        try { $er.EntryID = [string]$mail.EntryID } catch { }
                        try { $er.MessageId = [string](Get-MessageId $mail) } catch { }
                        try { $ep2 = $mail.Parent; $er.フォルダ = [string]$ep2.FolderPath; $er.StoreID = [string]$ep2.StoreID } catch { }
                        try { $er.分類項目 = (@(Get-CategoryList ([string]$mail.Categories)) -join ', ') } catch { }
                        $allRows.Add($er)
                    }
                    else { $rows.Add($er) }
                }
                finally {
                    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) } catch { }
                    if (($count % 50) -eq 0) { [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
                }
            }
        }
    }
    catch {
        if (Test-OutlookDisconnected $_) { $fatal = 'Outlook との接続が切断されました（Outlook が終了した可能性があります）。' }
        else { $fatal = "処理が途中で停止しました: $($_.Exception.Message)" }
    }
    Write-Progress -Activity 'メールを確認中' -Completed

    if ($Compare) {
        # --- 照合：人が処理したメールと、ツールが拾うメールを、識別番号で1通ずつ突き合わせる ---
        $out = New-Object System.Collections.Generic.List[object]
        $picked = @('処理する', '要確認', '要確認（リンク）', '手作業で確認')
        # 人が処理したメールの差出人（アドレスと、会社ごとのドメイン。フリーメールなど共用のドメインは除く）
        $humanAdrs = @{}; $humanDomains = @{}
        $sharedDomains = @($Config.VendorList.SharedDomains | Where-Object { $_ } | ForEach-Object { ([string]$_).ToLower() })
        foreach ($hk in @($human.Keys)) {
            $ha = [string]$human[$hk].SenderAdr
            if (-not $ha) { continue }
            $humanAdrs[$ha] = $true
            $hd = ''
            try { $hd = [string](Get-BaseDomain (Get-AddrDomain $ha)) } catch { }
            if ($hd -and ($sharedDomains -notcontains $hd)) { $humanDomains[$hd] = $true }
        }
        foreach ($row in $allRows) {
            $ra = [string]$row.SenderAdr
            if (-not $ra) { $row.差出人の区分 = '不明'; continue }
            $rd = ''
            try { $rd = [string](Get-BaseDomain (Get-AddrDomain $ra)) } catch { }
            $inHuman = ($humanAdrs.ContainsKey($ra) -or ($rd -and $humanDomains.ContainsKey($rd)))
            $inList = $false
            try { if (Find-VendorBySender $ra) { $inList = $true } } catch { }
            if ($inHuman -and $inList) { $row.差出人の区分 = '処理済みと同じ差出人・業者一覧にあり' }
            elseif ($inHuman) { $row.差出人の区分 = '処理済みと同じ差出人' }
            elseif ($inList) { $row.差出人の区分 = '業者一覧にあり' }
            else { $row.差出人の区分 = 'どちらでもない' }
        }
        foreach ($row in $allRows) {
            $h = $null
            $row.人の処理 = Get-HumanState $row $human $true
            if ($row.MessageId -and $human.ContainsKey($row.MessageId)) { $h = $human[$row.MessageId]; $h.Found = $true }
            $isPicked = (($picked -contains [string]$row.判定) -and $row.Listed)
            if ($h) {
                $row.フォルダ = $h.Folder
                $row.控えの分類項目 = (@(Get-CategoryList ([string]$h.Categories)) -join ', ')
                if ($isPicked) { $row.照合 = '一致' }
                elseif ($row.判定 -eq 'スキップ') { $row.照合 = 'スキップ（設定で飛ばすメール）' }
                else { $row.照合 = '取りこぼし' }
                # 念のため、件名と受信日時も同じかを確かめる
                if ([string]$row.件名 -ne [string]$h.Subject -or [string]$row.受信日時 -ne $h.Received.ToString('yyyy/MM/dd HH:mm')) { $row.照合 += '（件名か受信日時が控えと違う）' }
            }
            elseif ($isPicked) { $row.照合 = 'ツールだけ（人は未処理）' }
            elseif ([string]$row.判定 -eq 'エラー') { $row.照合 = '確認中にエラー' }
            else { continue }
            $out.Add($row)
        }
        foreach ($mid in @($human.Keys)) {
            $h = $human[$mid]
            if ($h.Found) { continue }
            $nr = New-Row
            $nr.照合 = '元のメールが見つからない'
            $nr.人の処理 = "済み（控え「$($h.Folder)」）"
            $nr.理由 = '調べた範囲に、控えと同じメールがありません（元のメールが削除・移動された可能性）'
            $nr.受信日時 = $h.Received.ToString('yyyy/MM/dd HH:mm'); $nr.差出人 = $h.Sender; $nr.件名 = $h.Subject; $nr.フォルダ = $h.Folder; $nr.控えの分類項目 = (@(Get-CategoryList ([string]$h.Categories)) -join ', ')
            $out.Add($nr)
        }
        if ($StoreCheck -or ($Watch -and $scRoot)) {
            # ================= 保存もれの確認 =================
            Write-Host ''
            Write-Host "保存先フォルダを確認しています: $scRoot"
            # 差し替え前のファイルを入れるフォルダの名前（Check.StorageOldFolders。書いていなければ old）
            $scOldNames = @('old')
            try { if ($Config.Check -and ($Config.Check.PSObject.Properties.Name -contains 'StorageOldFolders')) { $scOldNames = @($Config.Check.StorageOldFolders | Where-Object { $_ } | ForEach-Object { [string]$_ }) } } catch { }
            $scFiles = New-Object System.Collections.Generic.List[object]
            try { Get-ChildItem -LiteralPath $scRoot -Recurse -File -ErrorAction SilentlyContinue | ForEach-Object { $scFiles.Add($_) } } catch { }
            $scBySize = @{}; $scHashCache = @{}
            $scNameList = New-Object System.Collections.Generic.List[object]
            foreach ($sf in $scFiles) {
                $k = [string][long]$sf.Length
                if (-not $scBySize.ContainsKey($k)) { $scBySize[$k] = New-Object System.Collections.Generic.List[object] }
                $scBySize[$k].Add($sf)
                $when = $sf.LastWriteTime
                if ($sf.CreationTime -gt $when) { $when = $sf.CreationTime }
                $scNameList.Add([pscustomobject]@{ File = $sf; Text = (ConvertTo-MatchText ([string]$sf.BaseName)); When = $when; Month = (Get-StoreMonth $sf $scRoot); Old = (Test-StoreOld $sf $scRoot $scOldNames) })
            }
            # まず、すべてのメールの添付について、中身が同じファイルを探しておく
            #   （ほかのメールの添付と中身が同じファイルは、「会社名の入ったファイル」の目安には使わない）
            $scSame = @{}; $scUsed = @{}
            foreach ($row in $out) {
                foreach ($ai in @($row.AttInfo)) {
                    $h = [string]$ai.Hash
                    if (-not $h -or $scSame.ContainsKey($h)) { continue }
                    $hitList = New-Object System.Collections.Generic.List[object]
                    foreach ($sf in @(Find-StoredSame $h ([long]$ai.Size) $scBySize $scHashCache)) {
                        $hitList.Add([pscustomobject]@{ File = $sf; Old = (Test-StoreOld $sf $scRoot $scOldNames) })
                        $scUsed[[string]$sf.FullName] = $true
                    }
                    $scSame[$h] = $hitList
                }
            }
            $scRows = New-Object System.Collections.Generic.List[object]
            foreach ($row in $out) {
                $isDone = ([string]$row.人の処理).StartsWith('済み')
                $jud = [string]$row.判定
                $isLink = ($jud -eq '要確認（リンク）')
                # 調べるメール：人がコピー済みのメール全部と、人はまだだが、ツールが請求書（添付・ほぼ請求書のリンク）と判断したメール
                if (-not $isDone) {
                    if ($jud -ne '処理する' -and -not ($isLink -and (Get-LinkSubjectWord ([string]$row.件名)))) { continue }
                }
                $recv = [datetime]::MinValue
                try { $recv = [datetime]::ParseExact([string]$row.受信日時, 'yyyy/MM/dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) } catch { $recv = [datetime]::MinValue }
                $state = ''; $detail = ''
                # 人の控えのフォルダの月（「11月分」なら 11）。保存先でも、同じ月のフォルダを見る
                $rowMonth = 0
                if ($isDone) {
                    $fm = [regex]::Match([string]$row.フォルダ, '(?<!\d)(\d{1,2})\s*月')
                    if ($fm.Success) { $rowMonth = [int]$fm.Groups[1].Value }
                }
                if ($row.NoticeOnly) { $state = '添付なし（お知らせ）' }
                else {
                    $infos = @($row.AttInfo)
                    $must = $infos
                    if ($jud -eq '処理する') {
                        $ft = @($row.Files | ForEach-Object { [string]$_.Temp })
                        $must = @($infos | Where-Object { $ft -contains [string]$_.Temp })
                    }
                    $found = @(); $foundOld = @(); $missing = @()
                    if (-not $isLink) {
                        foreach ($ai in $must) {
                            $cur = $null; $old = $null
                            $h = [string]$ai.Hash
                            if ($h -and $scSame.ContainsKey($h)) {
                                foreach ($e in $scSame[$h]) { if ($e.Old) { if (-not $old) { $old = $e.File } } elseif (-not $cur) { $cur = $e.File } }
                            }
                            if ($cur) { $found += (Get-StoreRel $cur $scRoot) } elseif ($old) { $foundOld += (Get-StoreRel $old $scRoot) } else { $missing += [string]$ai.Name }
                        }
                    }
                    # 請求書と判断しなかったほうの添付が、保存先にあるか（人は、そちらを保存したことになる）
                    $foundAlt = @()
                    if ($jud -eq '処理する' -and $missing.Count -gt 0) {
                        foreach ($ai in $infos) {
                            if ($ft -contains [string]$ai.Temp) { continue }
                            $h = [string]$ai.Hash
                            if ($h -and $scSame.ContainsKey($h)) {
                                foreach ($e in $scSame[$h]) { if (-not $e.Old) { $foundAlt += (Get-StoreRel $e.File $scRoot); break } }
                            }
                        }
                    }
                    $parts = @()
                    if ($missing.Count -gt 0 -and ($jud -eq '処理する' -or ($found.Count -eq 0 -and $foundOld.Count -eq 0))) { $parts += ('見当たらない添付：' + ($missing -join ' / ')) }
                    if ($found.Count -gt 0) { $parts += ('保存先：' + ($found -join ' / ')) }
                    if ($foundOld.Count -gt 0) { $parts += ('差し替え前のフォルダ：' + ($foundOld -join ' / ')) }
                    # 「処理する」以外（要確認など）のメールは、添付のどれかが保存先にあれば「あり」とする（請求書ではない添付もあるため）
                    $complete = ($missing.Count -eq 0 -or $jud -ne '処理する')
                    if ($complete -and $found.Count -gt 0) { $state = 'あり' }
                    elseif ($complete -and $foundOld.Count -gt 0) { $state = 'あり（差し替え前）' }
                    elseif ($found.Count -eq 0 -and $foundAlt.Count -gt 0) {
                        $state = 'あり（別の添付）'
                        $parts += ('保存先（ツールが請求書と判断した添付とは、別の添付です）：' + ($foundAlt -join ' / '))
                    }
                    else {
                        if ($foundAlt.Count -gt 0) { $parts += ('保存先（請求書と判断しなかった添付）：' + ($foundAlt -join ' / ')) }
                        $bn = Find-StoredByName @(Get-RowCompanyCores $row) $recv $scNameList $rowMonth $scUsed
                        $byName = @($bn.Same); $byTaken = @($bn.Taken); $byOther = @($bn.Other)
                        # このメール自身の添付と同じ中身のファイルは、「ほかのメールの分」ではない
                        $ownRel = @($found) + @($foundAlt)
                        $byTaken = @($byTaken | Where-Object { $ownRel -notcontains (Get-StoreRel $_ $scRoot) })
                        if ($byName.Count -gt 0) { $parts += ('（目安）会社名の入ったファイル：' + (@($byName | ForEach-Object { Get-StoreRel $_ $scRoot }) -join ' / ')) }
                        elseif ($byTaken.Count -gt 0) { $parts += ('会社名の入ったファイルはあるが、ほかのメールの添付と同じ中身です（再送で差し替えたときなど）：' + (@($byTaken | ForEach-Object { Get-StoreRel $_ $scRoot }) -join ' / ')) }
                        elseif ($byOther.Count -gt 0) { $parts += ('（別の月のフォルダには、会社名の入ったファイルがあります：' + (@($byOther | ForEach-Object { Get-StoreRel $_ $scRoot }) -join ' / ') + '）') }
                        if ([string]$row.照合 -like '元のメール*') {
                            if ($byName.Count -gt 0) { $state = '似た名前あり' } else { $state = '調べられない' }
                        }
                        elseif ($isLink) {
                            if ($byName.Count -gt 0) { $state = 'リンク・似た名前あり' } else { $state = 'リンク・見当たらない' }
                        }
                        elseif ($byName.Count -gt 0) { $state = '似た名前あり' }
                        elseif ($byTaken.Count -gt 0) { $state = 'ほかのメールの分あり' }
                        elseif ($found.Count -gt 0 -or $foundOld.Count -gt 0) { $state = '一部なし' }
                        else {
                            $state = 'なし'
                            if ($must.Count -eq 0) { $parts = @('添付（PDF・画像）のないメールです') + $parts }
                        }
                        if ($jud -eq '対象外' -and ($state -eq 'なし' -or $state -eq '一部なし')) { $parts += '（ツールの判定は「対象外」です。請求書ではないメールかもしれません）' }
                    }
                    $detail = ($parts -join '　／　')
                }
                $row.保存 = $state
                $row.保存先のファイル = $detail
                $scRows.Add($row)
            }
        }
        if ($StoreCheck) {
            $scOrder = @{ 'なし' = 0; '一部なし' = 1; 'リンク・見当たらない' = 2; 'ほかのメールの分あり' = 3; '似た名前あり' = 4; 'リンク・似た名前あり' = 5; 'あり（別の添付）' = 6; 'あり' = 7; 'あり（差し替え前）' = 8; '添付なし（お知らせ）' = 9; '調べられない' = 10 }
            $scSorted = @($scRows | Sort-Object @{ Expression = { if (([string]$_.人の処理).StartsWith('済み')) { 0 } else { 1 } } }, @{ Expression = { $scOrder[[string]$_.保存] } }, @{ Expression = { $_.受信日時 }; Descending = $true })
            $scDone = @($scSorted | Where-Object { ([string]$_.人の処理).StartsWith('済み') })
            $scYet  = @($scSorted | Where-Object { -not ([string]$_.人の処理).StartsWith('済み') })
            $scMiss = @($scDone | Where-Object { [string]$_.保存 -eq 'なし' -or [string]$_.保存 -eq '一部なし' })
            $scLinkMiss = @($scDone | Where-Object { [string]$_.保存 -eq 'リンク・見当たらない' })
            $scYetMiss = @($scYet | Where-Object { [string]$_.保存 -notlike 'あり*' -and [string]$_.保存 -notlike '添付なし*' })
            $scCols = @('保存', '受信日時', '差出人', '件名', 'フォルダ', '添付ファイル', '保存先のファイル')
            $scBoxes = @()
            if ($scLinkMiss.Count -gt 0) {
                $scBoxes += [pscustomobject]@{
                    Title = "人はコピー済みの、リンクの請求書で、保存先にそれらしいファイルが見当たらないメール：$($scLinkMiss.Count) 件（目安）"
                    Lead  = 'リンクから受け取る請求書は、中身で比べられません。人の控えと同じ月のフォルダに、ファイル名に会社名が入っていて、メールの受信より後に入ったファイルがあるかどうかで見ています。ファイル名に会社名がないときや、名前の書き方が違うときは、保存してあっても、ここに出ます。'
                    Kind  = 'amber'; Rows = $scLinkMiss; Cols = $scCols; Fold = $false
                }
            }
            if ($scYetMiss.Count -gt 0) {
                $scBoxes += [pscustomobject]@{
                    Title = "人はまだ処理していないメールで、保存先にも見当たらないもの：$($scYetMiss.Count) 件"
                    Lead  = 'ツールは請求書（添付の請求書、または、ほぼ請求書のリンク）と判断したが、人の控えにコピーがなく、保存先にもファイルが見当たらないメールです。'
                    Kind  = 'blue'; Rows = $scYetMiss; Cols = @('保存', '判定', '受信日時', '差出人', '件名', '添付ファイル', '保存先のファイル'); Fold = $true
                }
            }
            $htmlPath = Join-Path $logDir ("保存もれ_$stamp.html")
            $csvPath  = Join-Path $logDir ("保存もれ_$stamp.csv")
            $scNote = "$($since.ToString('yyyy/MM/dd')) 以降に受信したメールについて、請求書の添付が、保存先のフォルダ（$scRoot。ファイル $($scFiles.Count) 個）に入っているかを調べました（読むだけで、何も変更していません）。" +
                "調べたメール $($scSorted.Count) 件（人がコピー済み $($scDone.Count) 件／人はまだ $($scYet.Count) 件）。" +
                "「保存」の列：「あり」は、添付と中身がまったく同じファイルが保存先にあるメールです。「なし」「一部なし」は、見当たらないメールです（保存するときに、印刷し直したり、ほかの PDF とまとめたりしたファイルは、中身が変わるので「なし」と出ます）。" +
                "「似た名前あり」「リンク・似た名前あり」は、中身では確かめられないが、人の控えと同じ月のフォルダに、会社名の入ったファイルが、メールの受信より後に入っているメールです（目安。ほかのメールの添付と中身が同じファイルと、差し替え前のフォルダのファイルは、数えません）。" +
                "「ほかのメールの分あり」は、同じ月のフォルダに会社名の入ったファイルはあるが、それが、同じ会社のほかのメールの添付と同じ中身のメールです（再送で差し替えたときに出ます。別の請求書なら、保存もれかもしれません）。" +
                "「あり（別の添付）」は、ツールが請求書と判断した添付ではなく、同じメールの別の添付が保存先にあるメールです。" +
                "「あり（差し替え前）」は、中身が同じファイルが、差し替え前のファイルを入れるフォルダ（$($scOldNames -join '、')）にだけあるメールです。" +
                "人はコピー済みなのに保存先に見当たらないメールは $($scMiss.Count) 件（いちばん上の赤い表）、リンクの請求書で見当たらないものは $($scLinkMiss.Count) 件（黄色の表）。"
            if ($fatal) { $scNote = "$fatal ここまでの分です。" + $scNote }
            Write-Report $scSorted $htmlPath $csvPath '保存もれの確認：請求書の添付が、保存先に入っているか' $scNote @('人の処理', '保存', '判定', '受信日時', '差出人', '件名', 'フォルダ', '添付ファイル', '保存先のファイル', '理由', 'フラグ', '分類項目') $scMiss "人はコピー済みなのに、保存先にファイルが見当たらないメール：$($scMiss.Count) 件（保存もれの候補）" $scCols $scBoxes
            Write-Host ''
            Write-Host '================ 保存もれの確認 ================'
            Write-Host "保存先                       : $scRoot（ファイル $($scFiles.Count) 個）"
            Write-Host "調べたメール                 : $($scSorted.Count) 件（$($since.ToString('yyyy/MM/dd')) 以降。人がコピー済み $($scDone.Count) 件／人はまだ $($scYet.Count) 件）"
            foreach ($grp in @(@('人がコピー済みのメール', $scDone), @('人はまだ処理していないメール（ツールが請求書と判断したもの）', $scYet))) {
                $gRows = @($grp[1])
                Write-Host ''
                Write-Host ("---- " + [string]$grp[0] + " : $($gRows.Count) 件 ----")
                foreach ($g in ($gRows | Group-Object 保存 | Sort-Object @{ Expression = { $scOrder[[string]$_.Name] } })) {
                    $gc = 'Gray'
                    if ($g.Name -like 'あり*') { $gc = 'Green' } elseif ($g.Name -eq 'なし' -or $g.Name -eq '一部なし') { $gc = 'Red' } elseif ($g.Name -like '*似た名前あり' -or $g.Name -eq 'リンク・見当たらない') { $gc = 'Yellow' }
                    Write-Host ("  {0} : {1} 件" -f $g.Name, $g.Count) -ForegroundColor $gc
                }
            }
            Write-Host ''
            if ($scMiss.Count -eq 0) {
                Write-Host '---- 人はコピー済みなのに、保存先にファイルが見当たらないメール : 0 件 ----' -ForegroundColor Green
            } else {
                Write-Host "---- 人はコピー済みなのに、保存先にファイルが見当たらないメール : $($scMiss.Count) 件（一覧のいちばん上の赤い表） ----" -ForegroundColor Red
                $shownMiss = 0
                foreach ($mr in $scMiss) {
                    if ($shownMiss -ge 30) { Write-Host "    …（残り $($scMiss.Count - 30) 件は、一覧を見てください）"; break }
                    $mj = [string]$mr.件名
                    if ($mj.Length -gt 34) { $mj = $mj.Substring(0, 34) + '…' }
                    $md = [string]$mr.保存先のファイル
                    if ($md.Length -gt 70) { $md = $md.Substring(0, 70) + '…' }
                    Write-Host ("    ・{0} {1}「{2}」" -f [string]$mr.受信日時, [string]$mr.差出人, $mj)
                    Write-Host ("        {0}（控え「{1}」） {2}" -f [string]$mr.保存, [string]$mr.フォルダ, $md)
                    $shownMiss++
                }
            }
            Write-Host ''
            Write-Host '※「なし」は、添付と中身がまったく同じファイルがない、という意味です。印刷し直した PDF や、まとめた PDF は「なし」と出ます。'
            Write-Host "一覧 : $htmlPath"
            Write-Host ("かかった時間 : " + (Format-Elapsed (Get-ElapsedSeconds)))
            try { Start-Process -FilePath $htmlPath } catch { }
            Remove-Item -LiteralPath $TempDir -Recurse -Force -ErrorAction SilentlyContinue
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ns) } catch { }
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) } catch { }
            return
        }
        # 「ツールだけ」のメールを、見る順に分ける
        $humanHashes = @{}; $humanFolders = @{}
        foreach ($hk in @($human.Keys)) { if ($human[$hk].Folder) { $humanFolders[[string]$human[$hk].Folder] = $true } }
        foreach ($row in $out) { if ($row.照合 -like '一致*' -or $row.照合 -like '取りこぼし*') { foreach ($hh in @($row.Hashes)) { if ($hh) { $humanHashes[[string]$hh] = $true } } } }
        # 差出人ごとの「処理する」のメール（あとから再送・訂正版が届いているかを調べるため）
        $rowsBySender = @{}
        foreach ($row in $allRows) {
            if ($row.判定 -ne '処理する' -or -not $row.SenderAdr) { continue }
            $nk = [string]$row.SenderAdr
            if (-not $rowsBySender.ContainsKey($nk)) { $rowsBySender[$nk] = New-Object System.Collections.Generic.List[object] }
            $rowsBySender[$nk].Add($row)
        }
        foreach ($row in $out) {
            if ($row.照合 -notlike 'ツールだけ*') { continue }
            $same = @(@($row.Hashes) | Where-Object { $_ -and $humanHashes.ContainsKey([string]$_) }).Count
            if ($same -gt 0) { $row.優先度 = '低（同じ添付ファイルが、処理済みのメールにある）' }
            elseif ($row.判定 -eq '処理する') {
                $newerVer = ''
                try {
                    $nk = [string]$row.SenderAdr
                    if ($nk -and $rowsBySender.ContainsKey($nk)) { $newerVer = [string](Find-NewerVersion $row $rowsBySender[$nk]) }
                } catch { $newerVer = '' }
                if ($row.CopyFolderName -and -not $humanFolders.ContainsKey([string]$row.CopyFolderName)) { $row.優先度 = "低（コピー先の月の控えフォルダ「$($row.CopyFolderName)」がない）" }
                elseif ($newerVer) { $row.優先度 = "低（あとから再送・訂正版が届いている：$newerVer）" }
                elseif ($row.NoticeOnly) { $row.優先度 = '中（お知らせのメール。メールだけコピーします）' }
                elseif ($row.BySubject) { $row.優先度 = '中（件名で請求書と判断。添付の文字は読み取れていません）' }
                else { $row.優先度 = '高（請求書と判断）' }
            }
            elseif ($row.判定 -eq '要確認（リンク）' -and (Get-LinkSubjectWord ([string]$row.件名))) { $row.優先度 = '高（請求書のリンクと判断：件名に「' + (Get-LinkSubjectWord ([string]$row.件名)) + '」）' }
            elseif ($row.判定 -eq '要確認（リンク）' -and $row.LinkWeak) { $row.優先度 = '低（リンクが請求書用かは不明）' }
            elseif ($row.判定 -eq '要確認' -and ([string]$row.理由).StartsWith('ファイル名は「')) { $row.優先度 = '低（ファイル名が、ほかの書類）' }
            elseif ($row.判定 -eq '要確認' -and ([string]$row.理由).StartsWith('件名が「')) { $row.優先度 = '低（注文書のやりとりで、ファイル名が番号だけ）' }
            else { $row.優先度 = '中' }
        }
        if ($Watch) {
            # ================= 未処理チェック =================
            # 人が「確認済み」とした分類項目（Watch.IgnoreCategories）。付いているメールは、上の表に出さない
            $wIgnore = @('確認済')
            try { if ($Config.Watch -and ($Config.Watch.PSObject.Properties.Name -contains 'IgnoreCategories')) { $wIgnore = @($Config.Watch.IgnoreCategories | Where-Object { $_ } | ForEach-Object { [string]$_ }) } } catch { }
            foreach ($row in $out) {
                $hum = [string]$row.人の処理; $pri = [string]$row.優先度; $jud = [string]$row.判定; $sv = [string]$row.保存
                $state = ''
                if ($hum.StartsWith('済み')) {
                    if ($jud -ne '対象外' -and ($sv -eq 'なし' -or $sv -eq '一部なし')) { $state = '保存もれ？' }
                    elseif ($sv -eq 'リンク・見当たらない') { $state = '保存もれ？（リンク）' }
                    else { $state = '処理済み' }
                }
                elseif ($jud -eq 'エラー') { $state = '確認できない'; $row.保存先のファイル = '' }
                elseif ([string]$row.照合 -notlike 'ツールだけ*') { $state = '対応不要らしい' }
                else {
                    # 見る順：高＝請求書と判断、中＝請求書かもしれない、低＝たぶん不要
                    $lv = '低'
                    if ($pri.StartsWith('高')) { $lv = '高' } elseif ($pri.StartsWith('中')) { $lv = '中' }
                    # 月が変わったばかりで、人の控えにその月のフォルダがまだないときも、未処理として出す
                    if ($pri.StartsWith('低（コピー先の月の控えフォルダ')) { if ($row.NoticeOnly -or $row.BySubject) { $lv = '中' } else { $lv = '高' } }
                    $cats = @(Get-CategoryList ([string]$row.分類項目))
                    $isIgnored = $false
                    foreach ($ic in $wIgnore) { if ($cats -contains $ic) { $isIgnored = $true } }
                    if ($isIgnored) { $state = '確認済み' }
                    elseif ($lv -eq '低') { $state = '対応不要らしい' }
                    elseif ($hum.StartsWith('分類項目だけ')) { $state = 'コピーもれ？' }
                    elseif ($sv -eq 'あり') { $state = 'コピーもれ？' }   # 保存先に PDF はあるのに、控えにメールのコピーがない
                    elseif ($lv -eq '高') { if ($jud -eq '要確認（リンク）') { $state = '未処理（リンク）' } else { $state = '未処理（請求書）' } }
                    else { $state = '要確認' }
                    # 人がまだ処理していないメールは、保存先にないのが当たり前なので、「見当たらない」とは書かない
                    if ($sv -eq 'あり') { $row.保存先のファイル = '保存先に PDF はあります（' + [string]$row.保存先のファイル + '）。控えにメールのコピーがありません' }
                    else { $row.保存先のファイル = '' }
                }
                $row.確認 = $state
                $row.コピー先 = ''   # コピー先は、ツールがコピーしたメールにだけ書く
                # ツールの見立て（一覧に出す言葉）
                $mt = ''
                if ($jud -eq '処理する') { if ($row.NoticeOnly) { $mt = 'お知らせ（カードの支払いなど）' } elseif ($row.BySubject) { $mt = '請求書（件名で判断）' } else { $mt = '請求書（添付）' } }
                elseif ($jud -eq '要確認（リンク）') { $mt = '請求書のリンク' }
                elseif ($jud -eq '要確認') { $mt = '請求書かもしれない' }
                elseif ($jud -eq '手作業で確認') { $mt = '中を確認できない（ZIP など）' }
                elseif ($jud -eq '対象外') { $mt = '請求書ではなさそう' }
                elseif ($jud -eq 'エラー') { $mt = 'ツールが中を確かめられなかった' }
                elseif ($jud) { $mt = $jud }
                $row.見立て = $mt
            }
            # ---- メールのコピー（Watch.AutoCopy）----
            #   人がまだ処理していない、請求書の添付があるメール（確認が「未処理（請求書）」）を、コピー先の「○月分」へコピーする
            #   PDF は保存しない。元のメールは変えない。リンクの請求書・要確認のメールは、下で、それぞれのフォルダへコピーする
            $wAuto = $true; $wAsk = $true
            try { if ($Config.Watch -and ($Config.Watch.PSObject.Properties.Name -contains 'AutoCopy')) { $wAuto = [bool]$Config.Watch.AutoCopy } } catch { }
            try { if ($Config.Watch -and ($Config.Watch.PSObject.Properties.Name -contains 'AskBeforeCopy')) { $wAsk = [bool]$Config.Watch.AskBeforeCopy } } catch { }
            # 前にツールがコピーしたメール（コピー先に、同じメールがある）
            foreach ($row in $out) {
                if ([string]$row.確認 -eq '未処理（請求書）' -and $row.MessageId -and $copied.ContainsKey([string]$row.MessageId)) {
                    $row.確認 = 'ツールがコピー済み'
                    $row.コピー先 = $copyLabel + '\' + [string]$copied[[string]$row.MessageId]
                }
            }
            # リンクの請求書・要確認のメールも、コピー先の、それぞれのフォルダへコピーする（フォルダの名前が空なら、しない）
            #   これらは、コピーしても「確認」を変えない（人が見るメールのまま）。前にコピーしたものは、もう一度はコピーしない
            $wKeep = @{}
            foreach ($row in $out) {
                $wst = [string]$row.確認
                $wfn = ''
                if ($wst -eq '未処理（リンク）') { $wfn = $WatchLinkFolder } elseif ($wst -eq '要確認') { $wfn = $WatchCheckFolder }
                if (-not $wfn) { continue }
                if ($row.MessageId -and $copied.ContainsKey([string]$row.MessageId)) {
                    $row.コピー先 = $copyLabel + '\' + [string]$copied[[string]$row.MessageId]
                    continue
                }
                if (-not $row.EntryID) { continue }
                $row.CopyFolderName = $wfn
                $wKeep[[string]$row.EntryID] = $wst
            }
            $wTodo = @($out | Where-Object { $_.EntryID -and $_.CopyFolderName -and ([string]$_.確認 -eq '未処理（請求書）' -or $wKeep.ContainsKey([string]$_.EntryID)) })
            $wTodoInv = @($wTodo | Where-Object { -not $wKeep.ContainsKey([string]$_.EntryID) }).Count
            $wTodoLink = @($wTodo | Where-Object { $wKeep.ContainsKey([string]$_.EntryID) -and [string]$wKeep[[string]$_.EntryID] -eq '未処理（リンク）' }).Count
            $wTodoChk = $wTodo.Count - $wTodoInv - $wTodoLink
            $wOk = 0; $wNg = 0
            $wCopyNote = ''
            $wCopyLines = @(); $wCopyPlace = ''   # 画面の「結果のまとめ」に出す、短い行
            if ($fatal) { $wCopyNote = '処理が途中で停止したため、メールのコピーは行っていません。' }
            elseif (-not $wAuto) { $wCopyNote = 'メールのコピーは行わない設定です。' }
            elseif ($wTodo.Count -eq 0) { $wCopyNote = 'コピー対象のメールはありませんでした。' }
            elseif ($human.Count -eq 0) {
                # 人の控えのフォルダから 1 通も読めないと、人が処理したメールまで「未処理」に見える。まちがって大量にコピーしないよう、止める
                $wCopyNote = '担当者の控えフォルダからメールを 1 件も読み取れなかったため、メールのコピーは行っていません（設定の Check の Folder をご確認ください）。'
                Write-Host ''
                Write-Host $wCopyNote -ForegroundColor Red
            }
            else {
                # コピー先の、本当の場所（Outlook での場所）を調べて、見せる
                $wPlace = ''; $wPlaceNote = ''
                try {
                    $wSeen = Get-OutlookFolderByPath $ns $copyMailbox ([string]$Olk.CopyRoot) $false
                    if ($wSeen) { $wPlace = ([string]$wSeen.FolderPath).TrimStart([char]92) }
                    else {
                        $wStore = $null
                        if ([string]::IsNullOrWhiteSpace($copyMailbox)) { $wStore = $ns.GetDefaultFolder(6).Parent } else { $wStore = $ns.Folders.Item($copyMailbox) }
                        $wPlace = ([string]$wStore.FolderPath).TrimStart([char]92) + '\' + [string]$Olk.CopyRoot
                        $wPlaceNote = '（このフォルダは、まだありません。コピーするときに作ります）'
                    }
                } catch { $wPlace = $copyLabel }
                if (-not $wPlace) { $wPlace = $copyLabel }
                # 念のため：設定のコピー先（CopyMailbox）と違う場所なら、コピーしない（フォルダも作らない）
                $wPlaceOk = $true
                if ([string]$Olk.CopyMailbox -and -not $wPlace.StartsWith(([string]$copyMailbox + '\'), [StringComparison]::OrdinalIgnoreCase)) { $wPlaceOk = $false }
                if (-not $wPlaceOk) {
                    $wCopyNote = "コピー先が設定の場所（$copyMailbox）と異なるため、メールのコピーは行っていません（$wPlace）。"
                    Write-Host ''
                    Write-Host $wCopyNote -ForegroundColor Red
                } else {
                Write-Host ''
                Write-Host "担当者が未処理のメール $($wTodo.Count) 件をコピーします。" -ForegroundColor Cyan
                if ($wTodoInv -gt 0)  { Write-Host "  請求書（添付）   $wTodoInv 件 → $wPlace\○月分" -ForegroundColor Cyan }
                if ($wTodoLink -gt 0) { Write-Host "  請求書（リンク） $wTodoLink 件 → $wPlace\$WatchLinkFolder" -ForegroundColor Cyan }
                if ($wTodoChk -gt 0)  { Write-Host "  要確認           $wTodoChk 件 → $wPlace\$WatchCheckFolder" -ForegroundColor Cyan }
                Write-Host "コピー先 : $wPlace $wPlaceNote" -ForegroundColor Cyan
                if (-not [string]$Olk.CopyMailbox) { Write-Host '  ※ コピー先は通常のメールボックス内です（設定の "CopyMailbox" が未設定のため）。' -ForegroundColor Yellow }
                Write-Host '（PDF の保存は行いません。元のメールは変更せず、コピーのみ作成します）'
                $wShown = 0
                foreach ($wr in $wTodo) {
                    if ($wShown -ge 40) { Write-Host "    …（残り $($wTodo.Count - 40) 件）"; break }
                    $wj = [string]$wr.件名
                    if ($wj.Length -gt 36) { $wj = $wj.Substring(0, 36) + '…' }
                    Write-Host ("    ・{0} {1}「{2}」 → {3}" -f [string]$wr.受信日時, [string]$wr.差出人, $wj, [string]$wr.CopyFolderName)
                    $wShown++
                }
                $wGo = $true
                if ($wAsk) {
                    $wAns = [string](Read-Host 'コピーを実行する場合は yes と入力して Enter を押してください（それ以外の入力では、コピーせずに一覧のみ作成します）')
                    $wGo = ($wAns.Trim() -eq 'yes')
                }
                if (-not $wGo) { $wCopyNote = 'メールのコピーは行っていません（yes が入力されなかったため）。' }
                else {
                    $wRoot = $null; $wRootErr = 'コピー先フォルダを開けません'
                    try { $wRoot = Get-OutlookFolderByPath $ns $copyMailbox ([string]$Olk.CopyRoot) $true } catch { $wRoot = $null }
                    $wi = 0
                    $wDoneNow = @{}; $wDup = @{}
                    foreach ($row in $wTodo) {
                        $wi++
                        Write-Progress -Activity 'メールをコピー中' -Status "$wi / $($wTodo.Count)" -PercentComplete (100 * $wi / $wTodo.Count)
                        $tmpCopy = $null; $copyItem = $null
                        try {
                            if (-not $wRoot) { throw $wRootErr }
                            # 同じメール（同じ識別番号）を、この回にもうコピーしていたら、もう一度はコピーしない
                            if ($row.MessageId -and $wDoneNow.ContainsKey([string]$row.MessageId)) {
                                $row.確認 = 'コピーした'
                                $row.コピー先 = [string]$wDoneNow[[string]$row.MessageId]
                                $row.理由 = '同一メールが 2 か所に存在するため、コピーは 1 回のみ実施　／　' + [string]$row.理由
                                $wDup[[string]$row.EntryID] = $true
                                continue
                            }
                            if ($row.StoreID) { $mail = $ns.GetItemFromID($row.EntryID, $row.StoreID) } else { $mail = $ns.GetItemFromID($row.EntryID) }
                            $dest = $null
                            try { $dest = $wRoot.Folders.Item($row.CopyFolderName) } catch { }
                            if (-not $dest) { $dest = $wRoot.Folders.Add($row.CopyFolderName) }
                            $tmpCopy  = $mail.Copy()
                            $copyItem = $tmpCopy.Move($dest)
                            $tmpCopy  = $null      # ここまで来れば、作りかけのコピーは残っていない
                            # コピーに付いてきた分類項目（人が元のメールに付けた「コピー済み」のしるしなど）を、コピーから外す
                            #   未処理チェックは、コピーにも元のメールにも、分類項目を付けない
                            try { [void](Remove-MailTags $copyItem $TagDropNames) } catch { }
                            $row.確認 = 'コピーした'
                            $row.コピー先 = $copyLabel + '\' + [string]$row.CopyFolderName
                            # Outlook が答える、コピーの本当の場所
                            try { $wReal = ([string]$copyItem.Parent.FolderPath).TrimStart([char]92); if ($wReal) { $row.コピー先 = $wReal } } catch { }
                            if ($row.MessageId) { $copied[[string]$row.MessageId] = [string]$row.CopyFolderName; $wDoneNow[[string]$row.MessageId] = [string]$row.コピー先 }
                            $wOk++
                        } catch {
                            $wErrText = Get-ErrorText $_
                            # コピー先へ移す前に失敗したときは、元のフォルダに、作りかけのコピー（ツールが今作ったもの）が残る。それを片付ける
                            $wLeft = ''
                            if ($tmpCopy) {
                                try { $tmpCopy.Delete(); $wLeft = '（作成途中のコピーは、削除済みアイテムへ移動しました）' }
                                catch { $wLeft = '（元のフォルダに、作成途中のコピーが 1 件残っている可能性があります）' }
                            }
                            $row.確認 = 'コピー失敗'
                            $row.理由 = 'コピー失敗：' + $wErrText + $wLeft + '　／　' + [string]$row.理由
                            $wNg++
                        }
                    }
                    Write-Progress -Activity 'メールをコピー中' -Completed
                    # コピーしたメールが、本当にコピー先にあるかを、コピー先を読み直して確かめる
                    $wFound = @{}
                    try {
                        if ($wRoot) {
                            $wcf = "[ReceivedTime] >= '" + $since.AddDays(-1).ToString('g') + "'"
                            foreach ($folder in (Get-AllFolders $wRoot $true)) {
                                foreach ($ci in $folder.Items.Restrict($wcf)) {
                                    try { if ($ci.Class -eq 43) { $wFound[(Get-MessageId $ci)] = $true } }
                                    finally { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ci) } catch { } }
                                }
                            }
                        }
                    } catch { }
                    $wSeenCount = 0
                    foreach ($row in $wTodo) {
                        if ([string]$row.確認 -ne 'コピーした') { continue }
                        if ($wDup.ContainsKey([string]$row.EntryID)) { continue }
                        if ($row.MessageId -and $wFound.ContainsKey([string]$row.MessageId)) { $wSeenCount++ }
                        else {
                            $row.確認 = 'コピー失敗'
                            $row.理由 = 'コピー後の再読込で、コピー先に該当メールを確認できません　／　' + [string]$row.理由
                            $wOk--; $wNg++
                        }
                    }
                    $wcInv = 0; $wcLink = 0; $wcChk = 0
                    $wNgKeep = 0   # リンク・要確認のメールで、コピーできなかった件数
                    foreach ($row in $wTodo) {
                        $wk = [string]$row.EntryID
                        if ([string]$row.確認 -eq 'コピー失敗' -and $wKeep.ContainsKey($wk)) { $wNgKeep++ }
                        if ([string]$row.確認 -ne 'コピーした') { continue }
                        if ($wDup.ContainsKey($wk)) { continue }   # 同じメールが 2 か所にあるとき、コピーは 1 回。件数も 1 回だけ数える
                        if (-not $wKeep.ContainsKey($wk)) { $wcInv++ } elseif ([string]$wKeep[$wk] -eq '未処理（リンク）') { $wcLink++ } else { $wcChk++ }
                    }
                    $wParts = @()
                    if ($wcInv -gt 0)  { $wParts += "請求書（添付） $wcInv 件を「○月分」" }
                    if ($wcLink -gt 0) { $wParts += "請求書（リンク） $wcLink 件を「$WatchLinkFolder」" }
                    if ($wcChk -gt 0)  { $wParts += "要確認 $wcChk 件を「$WatchCheckFolder」" }
                    if ($wcInv -gt 0)  { $wCopyLines += "請求書（添付） $wcInv 件　→　「○月分」" }
                    if ($wcLink -gt 0) { $wCopyLines += "請求書（リンク） $wcLink 件　→　「$WatchLinkFolder」" }
                    if ($wcChk -gt 0)  { $wCopyLines += "要確認 $wcChk 件　→　「$WatchCheckFolder」" }
                    if (($wNg - $wNgKeep) -gt 0) { $wCopyLines += "コピー失敗（請求書） $($wNg - $wNgKeep) 件：「要対応」の「エラー」に表示しています" }
                    if ($wNgKeep -gt 0) { $wCopyLines += "コピー失敗（リンク・要確認） $wNgKeep 件：分類は変更していません。理由は各メールの「判定理由」をご確認ください" }
                    if ($wOk -gt 0)    { $wCopyPlace = "コピー先：$wPlace（コピー後に再読込し、$wSeenCount 件の存在を確認済み）" }
                    if ($wOk -gt 0) { $wCopyNote = "メール $wOk 件をコピー先（$wPlace）へコピーしました：" + ($wParts -join '、') + "（コピー後にコピー先を再読込し、$wSeenCount 件の存在を確認済み）。" }
                    else { $wCopyNote = 'コピーできたメールはありません。' }
                    if ($wDup.Count -gt 0) { $wCopyNote += "同一メールが 2 件あったもの（$($wDup.Count) 件）は、1 回のみコピーしました。" }
                    if ($wNg -gt 0) { $wCopyNote += "コピーに失敗したメールが $wNg 件あります。" }
                }
                }
            }
            # リンクの請求書・要確認のメールは、コピーしても、人が見るメールのまま（「確認」を元に戻す。コピー先の列は残す）
            foreach ($row in $out) {
                $wk = [string]$row.EntryID
                #   コピーできなかったときも、分類は元のまま（「理由」に、できなかったわけが入っている）。次の回に、もう一度コピーする
                if ($wk -and $wKeep.ContainsKey($wk) -and ([string]$row.確認 -eq 'コピーした' -or [string]$row.確認 -eq 'コピー失敗')) { $row.確認 = [string]$wKeep[$wk] }
            }
            $wSorted = @($out | Sort-Object @{ Expression = { Get-ValueRank '確認' ([string]$_.確認) } }, @{ Expression = { $_.受信日時 }; Descending = $true })
            $wNew  = @($wSorted | Where-Object { [string]$_.確認 -eq 'コピーした' })
            $wFail = @($wSorted | Where-Object { [string]$_.確認 -eq 'コピー失敗' })
            $wRest = @($wSorted | Where-Object { [string]$_.確認 -eq '未処理（請求書）' })
            $wLink = @($wSorted | Where-Object { [string]$_.確認 -eq '未処理（リンク）' })
            $wPrev = @($wSorted | Where-Object { [string]$_.確認 -eq 'ツールがコピー済み' })
            $wErr  = @($wSorted | Where-Object { [string]$_.確認 -eq '確認できない' })
            $wHot  = @($wSorted | Where-Object { $wc = [string]$_.確認; $wc.StartsWith('未処理') -or $wc -eq 'コピーした' -or $wc -eq 'ツールがコピー済み' -or $wc -eq 'コピー失敗' -or $wc -eq '確認できない' })
            $wCopy = @($wSorted | Where-Object { [string]$_.確認 -eq 'コピーもれ？' })
            $wSave = @($wSorted | Where-Object { [string]$_.確認 -eq '保存もれ？' })
            $wSaveLink = @($wSorted | Where-Object { [string]$_.確認 -eq '保存もれ？（リンク）' })
            $wChk  = @($wSorted | Where-Object { [string]$_.確認 -eq '要確認' })
            $wNo   = @($wSorted | Where-Object { [string]$_.確認 -eq '対応不要らしい' })
            $wIgn  = @($wSorted | Where-Object { [string]$_.確認 -eq '確認済み' })
            $wDone = @($wSorted | Where-Object { [string]$_.確認 -eq '処理済み' })
            $wHotCols = @('確認', '受信日時', '差出人', '件名', '添付ファイル', 'コピー先', '理由')
            $wHotTitle = "要対応のメール：$($wHot.Count) 件（今回コピー済み $($wNew.Count) 件"
            if ($wPrev.Count -gt 0) { $wHotTitle += "／前回までにコピー済み $($wPrev.Count) 件" }
            if ($wFail.Count -gt 0) { $wHotTitle += "／コピー失敗 $($wFail.Count) 件" }
            if ($wErr.Count -gt 0) { $wHotTitle += "／判定不可 $($wErr.Count) 件" }
            if ($wRest.Count -gt 0) { $wHotTitle += "／未コピーの請求書 $($wRest.Count) 件" }
            $wHotTitle += "／請求書（リンク） $($wLink.Count) 件）"
            $wBoxes = @()
            if ($wCopy.Count -gt 0) {
                $wBoxes += [pscustomobject]@{
                    Title = "コピー漏れの疑いがあるメール：$($wCopy.Count) 件"
                    Lead  = '保存先に PDF はありますが、担当者の控えフォルダにメールのコピーが見当たらないメールです。' + $(if ($HumanDoneCategories.Count -gt 0) { '担当者が付ける分類項目（' + ($HumanDoneCategories -join '、') + '）は付いているものの、控えにコピーがないメールも、ここに表示します。' } else { '' })
                    Kind  = 'amber'; Rows = $wCopy; Cols = @('確認', '受信日時', '差出人', '件名', '分類項目', '添付ファイル', '保存先のファイル'); Fold = $false
                }
            }
            if ($wSave.Count -gt 0) {
                $wBoxes += [pscustomobject]@{
                    Title = "保存漏れの疑いがあるメール：$($wSave.Count) 件"
                    Lead  = '担当者によるコピーは完了していますが、請求書の添付と同一内容のファイルも、会社名を含むファイルも、保存先の該当月フォルダに見当たらないメールです。再印刷や一括保存を行った場合は、保存済みでも表示されることがあります。'
                    Kind  = 'amber'; Rows = $wSave; Cols = @('確認', '受信日時', '差出人', '件名', 'フォルダ', '添付ファイル', '保存先のファイル'); Fold = $false
                }
            }
            if ($wSaveLink.Count -gt 0) {
                $wBoxes += [pscustomobject]@{
                    Title = "請求書（リンク）で保存漏れの疑いがあるメール：$($wSaveLink.Count) 件（目安）"
                    Lead  = 'リンクから取得する請求書は内容での照合ができないため、保存先の該当月フォルダに、会社名を含むファイル名のファイルがあるかどうかで判定しています。会社名の表記が異なる場合は、保存済みでも表示されます。'
                    Kind  = 'amber'; Rows = $wSaveLink; Cols = @('確認', '受信日時', '差出人', '件名', 'フォルダ', '保存先のファイル'); Fold = $true
                }
            }
            if ($wChk.Count -gt 0) {
                $wBoxes += [pscustomobject]@{
                    Title = "請求書の可能性があるメール（要確認）：$($wChk.Count) 件"
                    Lead  = '請求に関連する可能性がありますが、請求書とは判定できなかったメールです。担当者は未処理です。お時間のあるときにご確認ください。'
                    Kind  = 'blue'; Rows = $wChk; Cols = @('確認', '見立て', '受信日時', '差出人', '件名', '添付ファイル', '理由'); Fold = $true
                }
            }
            $htmlPath = Join-Path $logDir ("未処理チェック_$stamp.html")
            $csvPath  = Join-Path $logDir ("未処理チェック_$stamp.csv")
            $tablePath = Join-Path $logDir ("未処理チェック_${stamp}_表.html")
            # 上の説明（1 行目が見出し、2 行目からは箇条書き）
            $wLines = @()
            $wLines += "$($since.ToString('yyyy/MM/dd')) 以降に受信したメール $count 件を確認しました。" + $wCopyNote
            $wLines += "要対応のメールは $($wHot.Count) 件です（最上部の赤い表）：今回コピー済み $($wNew.Count) 件" + $(if ($wPrev.Count -gt 0) { "、前回までにコピー済み $($wPrev.Count) 件" } else { '' }) + "、請求書（リンク） $($wLink.Count) 件" + $(if ($wRest.Count -gt 0) { "、未コピーの請求書 $($wRest.Count) 件" } else { '' }) + $(if ($wFail.Count -gt 0) { "、コピー失敗 $($wFail.Count) 件" } else { '' }) + $(if ($wErr.Count -gt 0) { "、判定不可 $($wErr.Count) 件" } else { '' }) + '。'
            $wLines += 'コピー済みのメール（前回までの分は、担当者の控えフォルダに未登録のもの）は、内容を確認のうえ PDF を保存してください。請求書（リンク）は、リンクからの取得を担当者が行ってください。'
            $wLines += "確認推奨：コピー漏れの疑い $($wCopy.Count) 件／保存漏れの疑い $($wSave.Count) 件（請求書（リンク）は $($wSaveLink.Count) 件）／要確認 $($wChk.Count) 件。"
            $wLines += "対応不要：処理済み $($wDone.Count) 件、対応不要（推定） $($wNo.Count) 件。担当者が処理済みかどうかは、担当者の控えフォルダに同一メールが存在するかどうかで判定しています。"
            $wLines += '本ツールは、PDF の保存、分類項目・フラグの変更を行いません。元のメールは変更していません。'
            if ($scRoot) { $wLines += "保存漏れは、保存先フォルダ（$scRoot）と照合して確認しました。" }
            else { $wLines += '保存先フォルダが未設定のため、保存漏れは確認していません（確認する場合は、system\config.json の "Check" の "StorageFolder" に保存先を設定してください）。' }
            if (@($wIgnore).Count -gt 0) { $wLines += "請求書に該当しないと確認したメールは、Outlook で分類項目「$($wIgnore -join '」「')」を付けると、次回以降、上の表に表示されなくなります（現在 $($wIgn.Count) 件。本ツールは分類項目を付けません）。" }
            if ($fatal) { $wLines[0] = "※ $fatal 処理が完了していません。停止時点までの結果です。" + $wLines[0] }
            $wNote = ($wLines -join "`n")
            Write-Report $wSorted $tablePath $csvPath '未処理チェック：要対応の請求メール' $wNote @('確認', '人の処理', '見立て', '受信日時', '差出人', '件名', '添付ファイル', '理由', '保存先のファイル', 'フォルダ', '分類項目') $wHot $wHotTitle $wHotCols $wBoxes @('コピー先', '判定', '請求日', '優先度', '保存', 'フラグ', '照合', '控えの分類項目') -IdsPath ([IO.Path]::ChangeExtension($htmlPath, '.ids'))
            # ふだん開く画面（左に分類、まん中に一覧、右に内容）
            $wAppNotes = @('本ツールは、PDF の保存、分類項目・フラグの変更を行いません。元のメールは変更していません。', '担当者が処理済みかどうかは、担当者の控えフォルダに同一メールが存在するかどうかで判定しています。')
            if ($scRoot) { $wAppNotes += "保存漏れは、保存先フォルダ（$scRoot）と照合して確認しました。" }
            else { $wAppNotes += '保存先フォルダが未設定のため、保存漏れは確認していません（確認する場合は、system\config.json の "Check" の "StorageFolder" に保存先を設定してください）。' }
            if (@($wIgnore).Count -gt 0) { $wAppNotes += "請求書に該当しないと確認したメールは、Outlook で分類項目「$($wIgnore -join '」「')」を付けると、次回以降「要対応」「確認推奨」に表示されなくなります（本ツールは分類項目を付けません）。" }
            $wAppSub = "実行日時：$((Get-Date).ToString('yyyy/MM/dd HH:mm'))　／　対象：$($since.ToString('yyyy/MM/dd')) 以降の受信メール $count 件"
            $wAppLead = "$($since.ToString('yyyy/MM/dd')) 以降に受信したメール $count 件を調べました。"
            Write-WatchApp -Rows $wSorted -HtmlPath $htmlPath -TableName ([IO.Path]::GetFileName($tablePath)) -CsvName ([IO.Path]::GetFileName($csvPath)) -Sub $wAppSub -Lead $wAppLead -CopyNote $wCopyNote -Notes $wAppNotes -Fatal ([string]$fatal) -TagMode ($HumanDoneCategories.Count -gt 0) -Version $ToolVersion -CopyLines $wCopyLines -CopyPlace $wCopyPlace
            Write-Host ''
            Write-Host '================ 未処理チェック 結果 ================'
            if ($fatal) {
                Write-Host "※ $fatal" -ForegroundColor Red
                Write-Host '※ 処理が完了していません。以下の件数は停止時点までの結果です。Outlook を再起動のうえ、再度実行してください。' -ForegroundColor Red
            }
            Write-Host "確認したメール                   : $count 件（$($since.ToString('yyyy/MM/dd')) 以降）"
            Write-Host "処理済み（対応不要）             : $($wDone.Count) 件" -ForegroundColor Green
            Write-Host ''
            Write-Host '---- 要対応 ----'
            Write-Host "  コピー済み（今回）             : $($wNew.Count) 件（内容を確認のうえ、PDF を保存してください）" -ForegroundColor $(if ($wNew.Count) { 'Cyan' } else { 'Gray' })
            if ($wPrev.Count -gt 0) { Write-Host "  コピー済み（前回まで）         : $($wPrev.Count) 件（担当者の控えには未登録。PDF の保存が未了であればご対応ください）" -ForegroundColor Cyan }
            if ($wFail.Count -gt 0) { Write-Host "  コピー失敗                     : $($wFail.Count) 件" -ForegroundColor Red }
            if ($wErr.Count -gt 0) { Write-Host "  判定不可（エラー）             : $($wErr.Count) 件（本ツールで内容を判定できなかったメールです。開いてご確認ください）" -ForegroundColor Red }
            if ($wRest.Count -gt 0) { Write-Host "  未コピー（請求書）             : $($wRest.Count) 件" -ForegroundColor Red }
            Write-Host "  請求書（リンク）               : $($wLink.Count) 件（リンクからの取得は、担当者が行ってください）" -ForegroundColor $(if ($wLink.Count) { 'Red' } else { 'Gray' })
            Write-Host '---- 確認推奨 ----'
            Write-Host "  コピー漏れの疑い               : $($wCopy.Count) 件" -ForegroundColor $(if ($wCopy.Count) { 'Yellow' } else { 'Gray' })
            if ($scRoot) {
                Write-Host "  保存漏れの疑い                 : $($wSave.Count) 件" -ForegroundColor $(if ($wSave.Count) { 'Yellow' } else { 'Gray' })
                Write-Host "  保存漏れの疑い（リンク・目安） : $($wSaveLink.Count) 件" -ForegroundColor $(if ($wSaveLink.Count) { 'Yellow' } else { 'Gray' })
            } else {
                Write-Host '  保存漏れの疑い                 : 未確認（保存先フォルダが未設定のため）'
            }
            Write-Host "  要確認（請求書の可能性）       : $($wChk.Count) 件" -ForegroundColor $(if ($wChk.Count) { 'Yellow' } else { 'Gray' })
            Write-Host ''
            Write-Host "対応不要（推定）                 : $($wNo.Count) 件"
            if ($wIgn.Count -gt 0) { Write-Host "除外設定済み（分類項目あり）     : $($wIgn.Count) 件" }
            if ($wCopyNote) { Write-Host ''; Write-Host $wCopyNote -ForegroundColor Cyan }
            $wLeft = @($wFail) + @($wErr) + @($wRest) + @($wLink)
            if ($wLeft.Count -gt 0) {
                Write-Host ''
                Write-Host '---- 要対応のメール（コピー失敗・判定不可・未コピー・請求書（リンク）） ----' -ForegroundColor Red
                $wShown = 0
                foreach ($wr in $wLeft) {
                    if ($wShown -ge 30) { Write-Host "    …（残り $($wLeft.Count - 30) 件は、結果画面でご確認ください）"; break }
                    $wj = [string]$wr.件名
                    if ($wj.Length -gt 36) { $wj = $wj.Substring(0, 36) + '…' }
                    Write-Host ("    ・{0} {1} {2}「{3}」" -f (Get-ValueLabel '確認' ([string]$wr.確認)), [string]$wr.受信日時, [string]$wr.差出人, $wj)
                    $wShown++
                }
            }
            Write-Host ''
            Write-Host "結果画面 : $htmlPath"
            Write-Host ("所要時間 : " + (Format-Elapsed (Get-ElapsedSeconds)))
            $wAppWin = $true
            try { if ($Config.Watch -and ($Config.Watch.PSObject.Properties.Name -contains 'AppWindow')) { $wAppWin = [bool]$Config.Watch.AppWindow } } catch { }
            Open-ResultPage $htmlPath $wAppWin
            Remove-Item -LiteralPath $TempDir -Recurse -Force -ErrorAction SilentlyContinue
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ns) } catch { }
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) } catch { }
            return
        }
        $porder = @{ '高' = 0; '中' = 1; '低' = 2 }
        $corder = @{ '取りこぼし' = 0; '元のメールが見つからない' = 1; 'ツールだけ（人は未処理）' = 2; 'スキップ（設定で飛ばすメール）' = 3; '一致' = 4 }
        $csorted = @($out | Sort-Object @{ Expression = { $k = ([string]$_.照合 -replace '（件名か受信日時が控えと違う）', ''); if ($k -like 'ツールだけ*' -and ([string]$_.優先度) -like '高*') { -1 } elseif ($corder.ContainsKey($k)) { $corder[$k] } else { 0 } } }, @{ Expression = { $pk = ([string]$_.優先度 + ' ').Substring(0, 1); if ($porder.ContainsKey($pk)) { $porder[$pk] } else { 9 } } }, @{ Expression = { $_.受信日時 }; Descending = $true })
        $nMatch = @($csorted | Where-Object { $_.照合 -like '一致*' }).Count
        $nMiss  = @($csorted | Where-Object { $_.照合 -like '取りこぼし*' }).Count
        $nGone  = @($csorted | Where-Object { $_.照合 -like '元のメール*' }).Count
        $nSkip  = @($csorted | Where-Object { $_.照合 -like 'スキップ*' }).Count
        $nOnly  = @($csorted | Where-Object { $_.照合 -like 'ツールだけ*' }).Count
        $nDiff  = @($csorted | Where-Object { $_.照合 -like '*控えと違う*' }).Count
        # --- 採点：人が処理したメールのうち、「添付で処理する」＋「リンクの候補」で拾えた数。全部拾えていれば満点 ---
        $scoreRest = @()
        foreach ($sr in $csorted) {
            $sk = [string]$sr.照合
            if ($sk -like '一致*') {
                if ($sr.判定 -eq '処理する') { $sr.採点 = '○（添付）' }
                elseif ($sr.判定 -eq '要確認（リンク）') { $sr.採点 = '○（リンク）' }
                else {
                    # 足りない分は、わけを書く（添付でもリンクでもないもの／読み取れなかったもの など）
                    $sy = [string]$sr.理由
                    if ($sr.判定 -eq '手作業で確認') { $sw = '手作業で確認：パスワード付きZIPなど、中を見られない' }
                    elseif ($sy -like '*添付・リンクはありません*') { $sw = 'お知らせ：添付もリンクもないメール' }
                    elseif ($sy -like '*添付からは読み取れない*') { $sw = '添付の文字を読み取れない' }
                    elseif ($sy.StartsWith('件名が「')) { $sw = '注文書のやりとりで、ファイル名が番号だけ' }
                    elseif ($sy -like '*自動では処理しません*') { $sw = '件名・本文に「請求」がない' }
                    elseif ($sy.StartsWith('ファイル名は「')) { $sw = 'ファイル名が、ほかの書類' }
                    else { $sw = [string]$sr.判定 }
                    $sr.採点 = '×（' + $sw + '）'; $scoreRest += $sr
                }
            }
            elseif ($sk -like '取りこぼし*') { $sr.採点 = '×（取りこぼし）'; $scoreRest += $sr }
            elseif ($sk -like 'スキップ*') { $sr.採点 = '×（スキップ）'; $scoreRest += $sr }
            elseif ($sk -like '元のメール*') { $sr.採点 = '－（元のメールが見つからず、採点できない）' }
        }
        $sPdf  = @($csorted | Where-Object { $_.採点 -eq '○（添付）' }).Count
        $sLink = @($csorted | Where-Object { $_.採点 -eq '○（リンク）' }).Count
        $sGot  = $sPdf + $sLink
        $sBase = $sGot + $scoreRest.Count
        $sPoint = 0
        if ($sBase -gt 0) { $sPoint = [int][Math]::Floor(100.0 * $sGot / $sBase) }
        if ($sBase -gt 0 -and $sGot -eq $sBase) { $scoreText = "満点（$sBase 件中 $sGot 件）" } else { $scoreText = "$sPoint 点（$sBase 件中 $sGot 件。満点まで あと $($scoreRest.Count) 件）" }
        # --- 人はまだ処理していないが、請求書と思われるメール（「ツールだけ」で、優先度が高） ---
        $hotRows = @($csorted | Where-Object { $_.照合 -like 'ツールだけ*' -and ([string]$_.優先度) -like '高*' } | Sort-Object @{ Expression = { $_.受信日時 }; Descending = $true })
        # --- 逆に、人は処理したが、ツールは自動では処理しないメール（はじいた・要確認・手作業・リンク） ---
        $gapOrder = @{ '対象外' = 0; 'スキップ' = 1; 'エラー' = 2; '要確認' = 3; '手作業で確認' = 4 }
        $gapRows = @($csorted | Where-Object { ($_.照合 -like '取りこぼし*' -or $_.照合 -like 'スキップ*' -or $_.照合 -like '一致*') -and $_.判定 -and $gapOrder.ContainsKey([string]$_.判定) } |
                     Sort-Object @{ Expression = { $gapOrder[[string]$_.判定] } }, @{ Expression = { $_.受信日時 }; Descending = $true })
        $gapLinkRows = @($csorted | Where-Object { $_.照合 -like '一致*' -and [string]$_.判定 -eq '要確認（リンク）' } | Sort-Object @{ Expression = { $_.受信日時 }; Descending = $true })
        $gapOut = @($gapRows | Where-Object { @('対象外', 'スキップ', 'エラー') -contains [string]$_.判定 }).Count
        $gapChk = @($gapRows | Where-Object { [string]$_.判定 -eq '要確認' }).Count
        $gapMan = @($gapRows | Where-Object { [string]$_.判定 -eq '手作業で確認' }).Count
        $gapCols = @('判定', '受信日時', '差出人', '件名', 'フォルダ', '理由', '添付ファイル')
        $topBoxes = @()
        if ($gapRows.Count -gt 0) {
            $topBoxes += [pscustomobject]@{
                Title = "人は処理したが、ツールは自動では処理しないメール：$($gapRows.Count) 件（ツールがはじいた $gapOut 件／要確認 $gapChk 件／手作業で確認 $gapMan 件）"
                Lead  = '人の控えにはあるのに、ツールにまかせると、コピーも保存もされないメールです。「判定」が「対象外」のものは、ツールが請求書ではないと見て、はじいたメールです。「フォルダ」は、人の控えの月です。'
                Kind  = 'amber'; Rows = $gapRows; Cols = $gapCols; Fold = $false
            }
        }
        if ($gapLinkRows.Count -gt 0) {
            $topBoxes += [pscustomobject]@{
                Title = "人は処理したが、ツールは「要確認（リンク）」としたメール：$($gapLinkRows.Count) 件"
                Lead  = 'リンクから受け取る請求書です。ツールは見つけて知らせるだけで、自動では受け取れません（人がリンクを開いて保存します）。'
                Kind  = 'blue'; Rows = $gapLinkRows; Cols = $gapCols; Fold = $true
            }
        }
        $htmlPath = Join-Path $logDir ("照合_$stamp.html")
        $csvPath  = Join-Path $logDir ("照合_$stamp.csv")
        $note = "$($since.ToString('yyyy/MM/dd')) 以降に受信したメールで、人が処理したもの $($human.Count) 件と、ツールが拾うものを、メールの識別番号で1通ずつ突き合わせました（何も変更していません）。" +
                "一致 $nMatch 件／取りこぼし $nMiss 件／元のメールが見つからない $nGone 件／スキップ $nSkip 件／ツールだけ $nOnly 件。" +
                "「分類項目」は元のメールに、「控えの分類項目」は控えのフォルダのコピーに付いているものです。" +
                "採点：$scoreText（添付で処理する $sPdf 件＋リンクの候補 $sLink 件。「採点」の列が × のメールが、足りない分です）。" +
                "人はまだ処理していないが、請求書と思われるメールは $($hotRows.Count) 件（いちばん上の赤い表）。" +
                "逆に、人は処理したが、ツールは自動では処理しないメールは $($gapRows.Count) 件（黄色の表。はじいた $gapOut 件／要確認 $gapChk 件／手作業で確認 $gapMan 件）、リンクの入口どまりは $($gapLinkRows.Count) 件（青い表）。"
        if ($fatal) { $note = "$fatal ここまでの分です。" + $note }
        Write-Report $csorted $htmlPath $csvPath '照合：人が処理したメールと、ツールが拾うメールの突き合わせ' $note @('人の処理', '照合', '採点', '優先度', '判定', '理由', '受信日時', '差出人', '件名', 'フォルダ', '分類項目', '控えの分類項目', 'フラグ', '差出人の区分', '請求日', '添付ファイル', '見出し' | Where-Object { $UseTitle -or $_ -ne '見出し' }) $hotRows "人はまだ処理していないが、請求書と思われるメール：$($hotRows.Count) 件（フラグが「なし」＝まだ手つかず。「完了」＝完了になっているが、控えが見当たらない。判定が「要確認（リンク）」のものは、リンクから受け取る請求書です）" @('判定', '受信日時', '差出人', '件名', '添付ファイル', 'フラグ', '分類項目', '請求日', '理由') $topBoxes

        Write-Host ''
        Write-Host '================ 照合 ================'
        Write-Host "調べたメール                 : $count 件（$($since.ToString('yyyy/MM/dd')) 以降）"
        Write-Host "人が処理したメール           : $($human.Count) 件"
        Write-Host "  一致（ツールも拾う）       : $nMatch 件" -ForegroundColor Green
        Write-Host "  取りこぼし（ツールは対象外）: $nMiss 件" -ForegroundColor $(if ($nMiss) { 'Red' } else { 'Gray' })
        Write-Host "  元のメールが見つからない   : $nGone 件" -ForegroundColor $(if ($nGone) { 'Yellow' } else { 'Gray' })
        if ($nSkip -gt 0) { Write-Host "  スキップ（設定で飛ばす）   : $nSkip 件" }
        Write-Host "ツールだけが拾ったメール     : $nOnly 件（人はまだ処理していない、または請求書ではない）" -ForegroundColor $(if ($nOnly) { 'Yellow' } else { 'Gray' })
        if ($nDiff -gt 0) { Write-Host "※ 識別番号は同じだが、件名か受信日時が控えと違うもの: $nDiff 件" -ForegroundColor Yellow }
        Write-Host ''
        Write-Host '---- 人は処理したが、ツールは自動では処理しないメール（一覧の黄色・青の表） ----'
        Write-Host "  ツールがはじいた（対象外など） : $gapOut 件" -ForegroundColor $(if ($gapOut) { 'Red' } else { 'Gray' })
        Write-Host "  要確認                         : $gapChk 件" -ForegroundColor $(if ($gapChk) { 'Yellow' } else { 'Gray' })
        Write-Host "  手作業で確認                   : $gapMan 件"
        Write-Host "  要確認（リンク）               : $($gapLinkRows.Count) 件（リンクから受け取る請求書。自動では受け取れません）"
        # 採点（人が処理したメールを、「添付で処理する」＋「リンクの候補」でどこまで拾えたか）
        Write-Host ''
        Write-Host '---- 採点（人が処理したメールを、ツールがどこまで拾えたか） ----'
        Write-Host "  ① 添付（PDF・画像）を読み取って「処理する」 : $sPdf 件"
        $sBySubj = @($csorted | Where-Object { $_.採点 -eq '○（添付）' -and $_.BySubject }).Count
        $sNotice = @($csorted | Where-Object { $_.採点 -eq '○（添付）' -and $_.NoticeOnly }).Count
        if ($sBySubj -gt 0) { Write-Host "       うち、添付の文字は読み取れないが、件名で請求書と判断 : $sBySubj 件" }
        if ($sNotice -gt 0) { Write-Host "       うち、お知らせのメール（メールだけコピー）           : $sNotice 件" }
        Write-Host "  ② リンクで受け取る請求書の候補               : $sLink 件"
        if ($sBase -gt 0 -and $sGot -eq $sBase) {
            Write-Host "  ①＋② : $sGot 件 ／ 人が処理したメール $sBase 件  →  満点（100 点）" -ForegroundColor Green
        } else {
            Write-Host "  ①＋② : $sGot 件 ／ 人が処理したメール $sBase 件  →  $sPoint 点（100 点満点）。満点まで あと $($scoreRest.Count) 件" -ForegroundColor Yellow
            Write-Host '  足りない分（一覧の「採点」の列が × のメール）:'
            foreach ($g in ($scoreRest | Group-Object 採点 | Sort-Object Count -Descending)) { Write-Host ("    {0} : {1} 件" -f $g.Name, $g.Count) }
            $shown = 0
            foreach ($sr in $scoreRest) {
                if ($shown -ge 15) { Write-Host ("    ・ほか {0} 件（一覧を見てください）" -f ($scoreRest.Count - $shown)); break }
                $sj = [string]$sr.件名
                if ($sj.Length -gt 30) { $sj = $sj.Substring(0, 30) + '…' }
                $sy = [string]$sr.理由
                if ($sy.Length -gt 60) { $sy = $sy.Substring(0, 60) + '…' }
                Write-Host ("    ・{0} {1}「{2}」" -f [string]$sr.受信日時, [string]$sr.差出人, $sj)
                Write-Host ("        {0} : {1}" -f [string]$sr.採点, $sy)
                $shown++
            }
        }
        if ($nGone -gt 0) { Write-Host "  （元のメールが見つからない $nGone 件は、ツールでは調べられないので、採点から除いています）" }
        Write-Host "  参考：「要確認」「手作業で確認」も含めて、ツールが拾えているメール : $nMatch 件（$sBase 件中。まったく拾えていない「取りこぼし」は $nMiss 件）"
        if ($sPdf -gt 0) {
            $sMonth = @($csorted | Where-Object { $_.採点 -eq '○（添付）' -and [string]$_.CopyFolderName -eq [string]$_.フォルダ }).Count
            Write-Host "  参考：①のうち、月のフォルダも人と同じ : $sMonth 件（$sPdf 件中）"
        }
        # 参考：大きな見出しを、どのくらい読み取れているか
        $ttlRows = @($csorted | Where-Object { ($_.照合 -like '一致*' -or $_.照合 -like 'ツールだけ*') -and ($_.判定 -eq '処理する' -or $_.判定 -eq '要確認') -and $_.添付ファイル })
        if ($UseTitle -and $ttlRows.Count -gt 0) {
            Write-Host ''
            Write-Host '---- 参考：添付の大きな見出しの読み取り（添付のあるメール） ----'
            foreach ($tg in ($ttlRows | Group-Object { ([string]$_.照合 -replace '（.*$', '') + '・' + [string]$_.判定 } | Sort-Object Name)) {
                $tparts = @($tg.Group | Group-Object { if ($_.TitleState) { [string]$_.TitleState } else { '調べていない' } } | Sort-Object Count -Descending | ForEach-Object { "$($_.Name) $($_.Count)" })
                Write-Host ("  {0} : {1} 件（見出し：{2}）" -f $tg.Name, $tg.Count, ($tparts -join '、'))
            }
            Write-Host '  （「調べていない」は、添付の中に「請求」の文字がないもの。「見つからず」は、大きな見出しを読み取れなかったもの）'
        }
        # 人はまだ処理していないが、請求書と思われるメール（1通ずつ）
        Write-Host ''
        if ($hotRows.Count -eq 0) {
            Write-Host '---- 人はまだ処理していないが、請求書と思われるメール : 0 件 ----'
        } else {
            Write-Host "---- 人はまだ処理していないが、請求書と思われるメール : $($hotRows.Count) 件（一覧のいちばん上の赤い表） ----" -ForegroundColor Red
            $hotLink = @($hotRows | Where-Object { [string]$_.判定 -eq '要確認（リンク）' }).Count
            if ($hotLink -gt 0) { Write-Host ("  うち、添付の請求書 : {0} 件／リンクで受け取る請求書 : {1} 件" -f ($hotRows.Count - $hotLink), $hotLink) }
            foreach ($fg in ($hotRows | Group-Object フラグ | Sort-Object Name -Descending)) {
                $fgNote = ''
                if ($fg.Name -eq 'なし') { $fgNote = '（まだ手つかず）' } elseif ($fg.Name -eq '完了') { $fgNote = '（完了になっているが、控えが見当たらない）' }
                Write-Host ("  フラグ {0} : {1} 件{2}" -f $fg.Name, $fg.Count, $fgNote)
                foreach ($hr in $fg.Group) {
                    $hj = [string]$hr.件名
                    if ($hj.Length -gt 34) { $hj = $hj.Substring(0, 34) + '…' }
                    $hf = [string]$hr.添付ファイル
                    if ($hf.Length -gt 50) { $hf = $hf.Substring(0, 50) + '…' }
                    Write-Host ("    ・{0} {1}「{2}」" -f [string]$hr.受信日時, [string]$hr.差出人, $hj)
                    if ([string]$hr.判定 -eq '要確認（リンク）') {
                        $hl = ''
                        if ([string]$hr.理由 -match 'リンク先：([^）]*)') { $hl = [string]$Matches[1] }
                        Write-Host ("        リンクで受け取る請求書（リンク先 : {0}）" -f $hl)
                    } else {
                        Write-Host ("        添付 : {0}" -f $hf)
                    }
                }
            }
        }
        # 「ツールだけ」の内訳（判定ごと・受信した月ごと・分類項目ごと）
        $only = @($csorted | Where-Object { $_.照合 -like 'ツールだけ*' })
        $breakdown = ''
        if ($only.Count -gt 0) {
            Write-Host ''
            Write-Host '---- 「ツールだけ」の内訳 ----'
            Write-Host '判定ごと:'
            foreach ($g in ($only | Group-Object 判定 | Sort-Object Count -Descending)) { Write-Host ("  {0} : {1} 件" -f $g.Name, $g.Count); $breakdown += "$($g.Name) $($g.Count) 件／" }
            $ol = @($only | Where-Object { $_.判定 -eq '要確認（リンク）' })
            if ($ol.Count -gt 0) { Write-Host ("  要確認（リンク）のうち、請求書用かは不明のリンク : {0} 件" -f @($ol | Where-Object { $_.LinkWeak }).Count) }
            Write-Host '受信した月ごと（判定別）:'
            foreach ($g in ($only | Group-Object { ([string]$_.受信日時).Substring(0, 7) } | Sort-Object Name)) {
                $parts = @($g.Group | Group-Object 判定 | Sort-Object Count -Descending | ForEach-Object { "$($_.Name) $($_.Count)" })
                Write-Host ("  {0} : {1} 件（{2}）" -f $g.Name, $g.Count, ($parts -join '、'))
            }
            Write-Host '分類項目ごと:'
            $skipCats = @($Olk.SkipCategories)
            $cNone = @($only | Where-Object { -not $_.分類項目 }).Count
            $cSkip = @($only | Where-Object { $c = @(Get-CategoryList ([string]$_.分類項目)); @($c | Where-Object { $skipCats -contains $_ }).Count -gt 0 }).Count
            $cOther = $only.Count - $cNone - $cSkip
            Write-Host "  分類項目なし : $cNone 件"
            Write-Host "  「$($skipCats -join '・')」あり : $cSkip 件（人が対象外と判断したメール）"
            Write-Host "  そのほかの分類項目あり : $cOther 件（確認者の名前など）"
            Write-Host '理由の多いもの（上位8つ）:'
            foreach ($g in ($only | Group-Object { (((([string]$_.理由) -replace 'ZIPの中を確認できません：.*$', 'ZIPの中を確認できません') -replace '（リンク先：.*$', '') -replace '（添付から読み取れた文字：.*$', '') -replace '（(?:[^（）]|（[^（）]*）)*\.[A-Za-z]{2,5}(?:[^（）]|（[^（）]*）)*）', '' } | Sort-Object Count -Descending | Select-Object -First 8)) { Write-Host ("  {0} 件 : {1}" -f $g.Count, $g.Name) }
            Write-Host '元のメールのフラグごと（対応ルールでは、処理したらコピー元を「完了」にする）:'
            foreach ($g in ($only | Group-Object フラグ | Sort-Object Count -Descending)) {
                $parts = @($g.Group | Group-Object 判定 | Sort-Object Count -Descending | ForEach-Object { "$($_.Name) $($_.Count)" })
                Write-Host ("  フラグ {0} : {1} 件（{2}）" -f $g.Name, $g.Count, ($parts -join '、'))
            }
        }
        if ($only.Count -gt 0) {
            Write-Host '見る順（優先度）ごと:'
            foreach ($g in ($only | Group-Object 優先度 | Sort-Object @{ Expression = { $pk = ([string]$_.Name + " ").Substring(0, 1); if ($porder.ContainsKey($pk)) { $porder[$pk] } else { 9 } } }, Name)) {
                $parts = @($g.Group | Group-Object 差出人の区分 | Sort-Object Count -Descending | ForEach-Object { "$($_.Name) $($_.Count)" })
                Write-Host ("  {0} : {1} 件（{2}）" -f $g.Name, $g.Count, ($parts -join '、'))
            }
            Write-Host '差出人ごと（人が処理したメールと同じ差出人か、業者一覧にあるか）:'
            foreach ($g in ($only | Group-Object 差出人の区分 | Sort-Object Count -Descending)) {
                $parts = @($g.Group | Group-Object 判定 | Sort-Object Count -Descending | ForEach-Object { "$($_.Name) $($_.Count)" })
                Write-Host ("  {0} : {1} 件（{2}）" -f $g.Name, $g.Count, ($parts -join '、'))
            }
            $op = @($only | Where-Object { $_.判定 -eq '処理する' })
            if ($op.Count -gt 0) {
                Write-Host '「処理する」の、ツールが決めたコピー先の月ごと（月の読み取り方別）:'
                foreach ($g in ($op | Group-Object CopyFolderName | Sort-Object { ConvertTo-Int ([string]$_.Name -replace '\D', '') })) {
                    $parts = @($g.Group | Group-Object DateSource | Sort-Object Count -Descending | ForEach-Object { "$($_.Name) $($_.Count)" })
                    Write-Host ("  {0} : {1} 件（{2}）" -f $g.Name, $g.Count, ($parts -join '、'))
                }
            }
        }
        # 参考：添付を先に見ることの効果（件名・本文に「請求」がないメールを、どれだけ拾っているか）
        Write-Host ''
        Write-Host '---- 参考：件名・本文に「請求」があるか（添付を先に見る効果） ----'
        foreach ($kind in @('一致', 'ツールだけ')) {
            $kr = @($csorted | Where-Object { $_.照合 -like ($kind + '*') })
            foreach ($g in ($kr | Group-Object TextWord | Sort-Object Name)) {
                $parts = @($g.Group | Group-Object 判定 | Sort-Object Count -Descending | ForEach-Object { "$($_.Name) $($_.Count)" })
                Write-Host ("  {0}・件名や本文に「請求」{1} : {2} 件（{3}）" -f $kind, $g.Name, $g.Count, ($parts -join '、'))
            }
        }
        # 参考：調べた全メールのフラグ（「完了」が請求書の処理のしるしになるかを見る）
        Write-Host ''
        Write-Host '---- 参考：調べた全メールのフラグ ----'
        foreach ($g in ($allRows | Group-Object フラグ | Sort-Object Count -Descending)) { Write-Host ("  フラグ {0} : {1} 件" -f $(if ($g.Name) { $g.Name } else { '不明' }), $g.Count) }
        # 請求日を読み取れなかった理由（「処理する」のメール。人が処理したものも、ツールだけのものも合わせて）
        $nodate = @($csorted | Where-Object { $_.判定 -eq '処理する' -and $_.DateMiss })
        if ($nodate.Count -gt 0) {
            Write-Host ''
            Write-Host '---- 請求日を読み取れなかった理由（「処理する」のメール） ----'
            foreach ($g in ($nodate | Group-Object DateMiss | Sort-Object Count -Descending)) { Write-Host ("  {0} 件 : {1}" -f $g.Count, $g.Name) }
        }
        # 参考：人が処理した「処理する」のメールで、受信した日と、人がコピーしたフォルダの月の関係（読み取れないときの月の決め方を考える材料）
        $bucketOf = { param($r) $dd = 0; try { $dd = [int]([string]$r.受信日時).Substring(8, 2) } catch { }; if ($dd -le 0) { '9 受信日不明' } elseif ($dd -le 5) { '1 受信 1〜5日' } elseif ($dd -le 10) { '2 受信 6〜10日' } elseif ($dd -le 20) { '3 受信 11〜20日' } else { '4 受信 21日〜' } }
        $relOf = { param($r)
            $fm = 0; if ([string]$r.フォルダ -match '(\d{1,2})月') { $fm = [int]$Matches[1] }
            $rm = 0; try { $rm = [int]([string]$r.受信日時).Substring(5, 2) } catch { }
            if ($fm -le 0 -or $rm -le 0) { '不明' } elseif ($fm -eq $rm) { '受信と同じ月' } elseif ((($rm + 10) % 12) + 1 -eq $fm) { '受信の前の月' } else { 'そのほか' } }
        $mh = @($csorted | Where-Object { $_.照合 -like '一致*' -and $_.判定 -eq '処理する' })
        if ($mh.Count -gt 0) {
            Write-Host ''
            Write-Host '---- 参考：受信した日と、人がコピーしたフォルダの月（人が処理した「処理する」のメール） ----'
            foreach ($g in ($mh | Group-Object { & $bucketOf $_ } | Sort-Object Name)) {
                $parts = @($g.Group | Group-Object { & $relOf $_ } | Sort-Object Name | ForEach-Object { "$($_.Name) $($_.Count)" })
                Write-Host ("  {0} : {1} 件（{2}）" -f $g.Name.Substring(2), $g.Count, ($parts -join '、'))
            }
            $mf = @($mh | Where-Object { $_.DateSource -eq '受信した月' })
            if ($mf.Count -gt 0) {
                Write-Host '  うち、日付を読み取れず受信した月で処理するもの:'
                foreach ($g in ($mf | Group-Object { & $bucketOf $_ } | Sort-Object Name)) {
                    $parts = @($g.Group | Group-Object { & $relOf $_ } | Sort-Object Name | ForEach-Object { "$($_.Name) $($_.Count)" })
                    Write-Host ("    {0} : {1} 件（{2}）" -f $g.Name.Substring(2), $g.Count, ($parts -join '、'))
                }
            }
        }
        # 「一致」（人が処理し、ツールも拾う）の内訳
        $matched = @($csorted | Where-Object { $_.照合 -like '一致*' })
        if ($matched.Count -gt 0) {
            Write-Host ''
            Write-Host '---- 「一致」の内訳 ----'
            foreach ($g in ($matched | Group-Object 判定 | Sort-Object Count -Descending)) { Write-Host ("  {0} : {1} 件" -f $g.Name, $g.Count) }
            $ml = @($matched | Where-Object { $_.判定 -eq '要確認（リンク）' })
            if ($ml.Count -gt 0) { Write-Host ("  要確認（リンク）のうち、請求書用かは不明のリンク : {0} 件" -f @($ml | Where-Object { $_.LinkWeak }).Count) }
            Write-Host '元のメールのフラグごと:'
            foreach ($g in ($matched | Group-Object フラグ | Sort-Object Count -Descending)) { Write-Host ("  フラグ {0} : {1} 件" -f $g.Name, $g.Count) }
            Write-Host '分類項目ごと（元のメール）:'
            foreach ($g in ($matched | Group-Object { if ($_.分類項目) { [string]$_.分類項目 } else { '（なし）' } } | Sort-Object Count -Descending)) { Write-Host ("  {0} : {1} 件" -f $g.Name, $g.Count) }
            Write-Host '控えの分類項目ごと（控えのフォルダのコピー）:'
            foreach ($g in ($matched | Group-Object { if ($_.控えの分類項目) { [string]$_.控えの分類項目 } else { '（なし）' } } | Sort-Object Count -Descending)) { Write-Host ("  {0} : {1} 件" -f $g.Name, $g.Count) }
            Write-Host '差出人ごと:'
            foreach ($g in ($matched | Group-Object 差出人の区分 | Sort-Object Count -Descending)) { Write-Host ("  {0} : {1} 件" -f $g.Name, $g.Count) }
            $mp = @($matched | Where-Object { $_.判定 -eq '処理する' })
            if ($mp.Count -gt 0) {
                Write-Host '「処理する」の、ツールが決めた月と、人がコピーしたフォルダ（月の読み取り方ごと）:'
                $okAll = 0
                foreach ($g in ($mp | Group-Object DateSource | Sort-Object Name)) {
                    $ok = @($g.Group | Where-Object { [string]$_.CopyFolderName -eq [string]$_.フォルダ }).Count
                    $okAll += $ok
                    Write-Host ("  {0} : {1} 件中 {2} 件が人と同じフォルダ" -f $g.Name, $g.Count, $ok)
                    foreach ($g3 in ($g.Group | Where-Object { [string]$_.CopyFolderName -ne [string]$_.フォルダ -and $_.DateMiss } | Group-Object DateMiss | Sort-Object Count -Descending)) { Write-Host ("      違ったものの、読み取れなかった理由 {0} 件 : {1}" -f $g3.Count, $g3.Name) }
                    foreach ($g2 in ($g.Group | Where-Object { [string]$_.CopyFolderName -ne [string]$_.フォルダ } | Group-Object { "ツール「$($_.CopyFolderName)」（受信 " + ([string]$_.受信日時).Substring(0, 7) + "）→ 人「$($_.フォルダ)」" } | Sort-Object Name)) { Write-Host ("      違い {0} 件 : {1}" -f $g2.Count, $g2.Name) }
                }
                Write-Host ("  合計 : {0} 件中 {1} 件が人と同じフォルダ" -f $mp.Count, $okAll)
            }
        }
        $missed = @($csorted | Where-Object { $_.照合 -like '取りこぼし*' })
        if ($missed.Count -gt 0) {
            Write-Host ''
            Write-Host '---- 「取りこぼし」の理由 ----'
            foreach ($g in ($missed | Group-Object { ((([string]$_.理由) -replace 'ZIPの中を確認できません：.*$', 'ZIPの中を確認できません') -replace '（リンク先：.*$', '') } | Sort-Object Count -Descending)) { Write-Host ("  {0} 件 : {1}" -f $g.Count, $g.Name) }
        }
        if ($script:OcrCount -gt 0) { Write-Host "（今回、新しく文字認識した添付 : $($script:OcrCount) 件）" }; if ($script:TitleCount -gt 0) { Write-Host "（今回、見出しを確かめるために読み直した添付 : $($script:TitleCount) 件。次回からは読み直しません）" }
        if ($script:OcrMissing) { Write-Host ("※ 文字認識が使えないため、添付の中身は確認できていません: " + $script:OcrNote) -ForegroundColor Yellow }
        if ($fatal) { Write-Host "※ $fatal" -ForegroundColor Red }
        Write-Host "一覧 : $htmlPath"
        Write-Host ("かかった時間 : " + (Format-Elapsed (Get-ElapsedSeconds)))
        try { Start-Process -FilePath $htmlPath } catch { }
    }
    else {
    # --- 会社名の確かめ（メール全体を見て） ---
    try { [void](Repair-ProjectCompany $rows) } catch { }
    # --- 再送・訂正版への差し替え（メール全体を見て） ---
    $resentCount = 0
    if (-not $fatal) { try { $resentCount = [int](Resolve-ResentMails $rows) } catch { $resentCount = 0 } }
    # --- 同じ名前になる添付を、元のファイル名の言葉で区別する ---
    #   （$rows は List[object]。@($rows) と書くと「引数の型が一致しません」で止まるので、そのまま回す）
    foreach ($dr in $rows) { if ($dr.判定 -eq '処理する') { try { Set-DistinctNames $dr } catch { } } }
    # --- 人がもう処理したメールか（表示のためだけ。判定は変えない） ---
    foreach ($dr in $rows) { try { $dr.人の処理 = Get-HumanState $dr $human $humanKnown } catch { } }
    $humanText = Get-HumanCountText $rows
    # --- 予定の一覧 ---
    $htmlPath = Join-Path $logDir ("請求メール処理_$stamp.html")
    $csvPath  = Join-Path $logDir ("請求メール処理_$stamp.csv")
    $order  = @{ '処理する' = 0; '要確認' = 1; '要確認（リンク）' = 2; '手作業で確認' = 3; 'エラー' = 4; '処理済み' = 5; 'スキップ' = 6; '対象外' = 7 }
    $sorted = @($rows | Sort-Object @{ Expression = { $order[[string]$_.判定] } }, @{ Expression = { $_.受信日時 }; Descending = $true })
    $todo   = @($sorted | Where-Object { $_.判定 -eq '処理する' })
    $cnt = @{}
    foreach ($k in $order.Keys) { $cnt[$k] = @($sorted | Where-Object { $_.判定 -eq $k }).Count }
    $cols = @('人の処理', '判定', '理由', '受信日時', '差出人', '件名', '分類項目', 'フラグ', '請求日', 'コピー先', '格納先', '添付ファイル', '格納するファイル名', '結果')

    $scanSec = Get-ElapsedSeconds
    $note = "かかった時間 $(Format-Elapsed $scanSec)。調べたメール $count 件。処理する $($todo.Count) 件／要確認 $($cnt['要確認']) 件／要確認（リンク） $($cnt['要確認（リンク）']) 件／手作業で確認 $($cnt['手作業で確認']) 件。" +
            "関係なさそうなメール $hidden 件は、一覧に出していません。まだ何も変更していません。"
    if ($humanText) { $note += "「人の処理」の列：$humanText（人の控えのフォルダにあるメールが「済み」です。「分類項目だけ」は、人が付ける分類項目はあるが、控えにないメールです。判定には使っていません）。" }
    if ($fatal) { $note = "$fatal ここまでの分を表示しています。" + $note }
    Write-Report $sorted $htmlPath $csvPath '請求メール処理：予定の一覧（まだ実行していません）' $note $cols

    Write-Host ''
    Write-Host '================ 予定 ================'
    Write-Host "調べたメール            : $count 件"
    Write-Host "  処理する              : $($todo.Count) 件" -ForegroundColor Green
    Write-Host "  要確認                : $($cnt['要確認']) 件（人が見て判断。自動では処理しません）" -ForegroundColor Yellow
    Write-Host "  要確認（リンク）      : $($cnt['要確認（リンク）']) 件（リンクから受け取る請求書らしきもの）" -ForegroundColor Yellow
    Write-Host "  手作業で確認          : $($cnt['手作業で確認']) 件（パスワード付きZIPなど）"
    Write-Host "  処理済み              : $($cnt['処理済み']) 件（前に処理したメール。何もしません）"
    Write-Host "  スキップ              : $($cnt['スキップ']) 件"
    if ($cnt['エラー'] -gt 0) { Write-Host "  エラー                : $($cnt['エラー']) 件" -ForegroundColor Red }
    Write-Host "  一覧に出していない    : $hidden 件（関係なさそうなメール）"
    if ($humanText) {
        Write-Host "人の処理（一覧の全部）  : $humanText"
        $todoHuman = Get-HumanCountText $todo
        if ($todoHuman) { Write-Host "  「処理する」の中では  : $todoHuman" }
    }
    if ($resentCount -gt 0) { Write-Host "  再送・訂正版への差し替え : $resentCount 件（古いほうは格納しません。一覧の「理由」「格納するファイル名」に書いています）" -ForegroundColor Cyan }
    if ($script:OcrCount -gt 0) { Write-Host "（今回、新しく文字認識した添付 : $($script:OcrCount) 件）" }; if ($script:TitleCount -gt 0) { Write-Host "（今回、見出しを確かめるために読み直した添付 : $($script:TitleCount) 件。次回からは読み直しません）" }
    if ($script:OcrMissing) { Write-Host ("※ 文字認識が使えないため、添付の中身は確認できていません: " + $script:OcrNote) -ForegroundColor Yellow }
    if ($script:VendorListNote) { Write-Host ("※ " + $script:VendorListNote + "（会社名は、読み取ったままの表記で付けます）") -ForegroundColor Yellow }
    elseif ($null -ne $script:VendorList) { Write-Host "業者一覧                : $(@($script:VendorList).Count) 件を読み込み（ファイル名の会社名を、一覧の表記にそろえます）" }
    if ($fatal) { Write-Host "※ $fatal" -ForegroundColor Red }
    Write-Host ''
    Write-Host "コピー先（Outlook）     : $copyLabel\○月分"
    Write-Host "格納先（フォルダ）      : $storageRoot\<年>\<月>"
    if (@($CopyDropCategories).Count -gt 0) { Write-Host ("コピーから外す分類項目  : " + (@($CopyDropCategories) -join '、') + '（コピーしたメールからだけ外します。元のメールは変えません）') }
    if (-not $addMark -or -not $markCategory) { Write-Host '付ける分類項目          : なし（コピー元にもコピー先にも、分類項目を付けません）' }
    elseif ($markOriginal) { Write-Host "付ける分類項目          : $markCategory（コピー元とコピー先）" } else { Write-Host "付ける分類項目          : $markCategory（コピー先だけ）" }
    Write-Host "予定の一覧              : $htmlPath"
    Write-Host ("かかった時間            : " + (Format-Elapsed $scanSec) + "（メールを調べ終わるまで）")
    try { Start-Process -FilePath $htmlPath } catch { }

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
        $runNote = 'メールのコピー・添付の格納を行います（分類項目やフラグは付けません）。'
        if ($addMark -and $markCategory) { $runNote = 'メールのコピー・添付の格納・分類項目の設定を行います。' }
        Write-Host ("「処理する」の $($todo.Count) 件について、" + $runNote) -ForegroundColor Cyan
        $answer = Read-Host '実行する場合は yes と入力して Enter（それ以外は何もせず終了）'
        if ($answer -eq 'yes') {
            $runStart = Get-Date
            # -------------------------------------------------------------------
            # 3. 実行（コピー → 格納 → 分類項目）
            # -------------------------------------------------------------------
            $copyRoot = Get-OutlookFolderByPath $ns $copyMailbox ([string]$Olk.CopyRoot) $true
            if ($markCategory -and $markOriginal) { try { if (-not $ns.Categories.Item($markCategory)) { [void]$ns.Categories.Add($markCategory) } } catch { try { [void]$ns.Categories.Add($markCategory) } catch { } } }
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
                        # コピーに付いてきた分類項目（人が元のメールに付けた「コピー済み」のしるしなど）を、コピーから外す
                        $droppedCats = @()
                        foreach ($dc in $CopyDropCategories) { try { if (Remove-MailCategory $copyItem ([string]$dc)) { $droppedCats += [string]$dc } } catch { } }
                        if ($droppedCats.Count -gt 0) { $did += 'コピーから分類項目「' + ($droppedCats -join '」「') + '」を外す' }
                    } else { $did += 'コピー済みのため省略' }

                    # 添付を格納（同じ中身のファイルがあれば入れない）
                    if (-not $row.NoticeOnly -and -not (Test-Path -LiteralPath $row.DestDir)) { New-Item -ItemType Directory -Path $row.DestDir -Force | Out-Null }
                    $saved = 0; $same = 0
                    # 再送・訂正版のときは、前に格納した古いファイルを「差し替え前」フォルダへ移してから入れる（消さない）
                    $movedOld = 0
                    foreach ($old in @($row.Replaces)) {
                        if (-not $old -or -not (Test-Path -LiteralPath $old -PathType Leaf)) { continue }
                        $oldDir = Join-Path (Split-Path -Parent $old) $ReplacedFolderName
                        if (-not (Test-Path -LiteralPath $oldDir)) { New-Item -ItemType Directory -Path $oldDir -Force | Out-Null }
                        Move-Item -LiteralPath $old -Destination (Get-FreeFilePath $oldDir (Split-Path -Leaf $old))
                        $movedOld++
                    }
                    foreach ($f in @($row.Files)) {
                        if (Find-SameFileInFolder $row.DestDir $f.Temp) { $same++; continue }
                        Copy-Item -LiteralPath $f.Temp -Destination (Get-FreeFilePath $row.DestDir $f.Name)
                        $saved++
                    }
                    if ($row.NoticeOnly) { $did += '格納なし（お知らせのメールのため、メールだけ）' } else { $did += "格納 $saved 件" }
                    if ($same -gt 0) { $did += "同じファイルがあり省略 $same 件" }
                    if ($movedOld -gt 0) { $did += "古いファイルを「$ReplacedFolderName」へ $movedOld 件" }

                    # しるしの分類項目（設定で「付ける」にしているときだけ。初期値は付けない）
                    if ($addMark -and $markCategory) {
                        if ($markOriginal) { Add-MailCategory $mail $markCategory }
                        if ($copyItem) { Add-MailCategory $copyItem $markCategory }
                        if ($markOriginal) { $did += '分類' } elseif ($copyItem) { $did += '分類（コピー先だけ）' }
                    }
                    $row.結果 = '完了（' + ($did -join '、') + '）'
                    $row.判定 = '処理済み'     # 処理が終わったメールは、一覧の判定を「処理済み」にする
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
            Write-Report $sorted $htmlPath $csvPath '請求メール処理：実行結果' "処理する $($todo.Count) 件のうち、完了 $okCount 件、エラー $ngCount 件。かかった時間：調べるのに $(Format-Elapsed $scanSec)、実行に $(Format-Elapsed $runSec)。処理が終わったメールは、判定が「処理済み」になっています（エラーのメールは「処理する」のまま）。"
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
    }
}

Remove-Item -LiteralPath $TempDir -Recurse -Force -ErrorAction SilentlyContinue
try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ns) } catch { }
try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) } catch { }
