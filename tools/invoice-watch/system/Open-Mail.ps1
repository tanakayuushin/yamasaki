<#
.SYNOPSIS
  一覧（HTML）のリンクから、メールを Outlook で開く。
  未処理チェックのときに自動で登録され（手動は system\リンクの登録.bat）、seikyumail: で始まるリンクをクリックしたときに、このプログラムが呼ばれる。
  受け取るのは「seikyumail:<メールの場所>.<データファイルの場所>」（どちらも英数字だけ）。それ以外の形は開かない。
  メールを開くだけで、何も変更しない。
#>
param([string]$Url = '')
$ErrorActionPreference = 'Stop'
function Show-Note {
    param([string]$Text)
    try {
        Add-Type -AssemblyName System.Windows.Forms
        [void][System.Windows.Forms.MessageBox]::Show($Text, '請求メールを開く')
    } catch { }
}
try {
    $u = [string]$Url
    if ($u -notmatch '^seikyumail:/*([0-9A-Fa-f]{16,2000})(?:\.([0-9A-Fa-f]{16,4000}))?/?$') {
        Show-Note 'リンクの形が正しくないため、開きません。'
        exit 1
    }
    $eid = [string]$Matches[1]
    $sid = [string]$Matches[2]
    $outlook = New-Object -ComObject Outlook.Application
    $ns = $outlook.GetNamespace('MAPI')
    if ($sid) { $item = $ns.GetItemFromID($eid, $sid) } else { $item = $ns.GetItemFromID($eid) }
    $item.Display()
    try { $item.GetInspector.Activate() } catch { }
}
catch {
    Show-Note ("メールを開けませんでした。Outlook を開いてから、もう一度クリックしてください。`n（メールが移動・削除されたときも開けません）`n`n" + $_.Exception.Message)
    exit 1
}
