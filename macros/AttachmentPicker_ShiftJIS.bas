Attribute VB_Name = "AttachmentPicker"
Option Explicit

'==============================================================================
' 添付 PDF の選択
'
'   「Outlook下書きメール作成」で全メールに添付する PDF（最大 2 つ）を、
'   エクスプローラーのファイル選択画面から選んで、シート「文面」のセルにパスを書き込みます。
'     添付PDF1 … 文面!B36
'     添付PDF2 … 文面!B38
'   セルにパスを直接貼り付けても構いません（空欄なら添付しません）。
'==============================================================================

' MailDraftCreator の ATTACH_CELL_1 / ATTACH_CELL_2 と同じ値にしておくこと
Private Const ATTACH1_CELL As String = "B36"
Private Const ATTACH2_CELL As String = "B38"

Public Sub 添付PDF1を選ぶ()
    PickPdfInto ATTACH1_CELL, "添付する PDF（1 つ目）を選んでください"
End Sub

Public Sub 添付PDF2を選ぶ()
    PickPdfInto ATTACH2_CELL, "添付する PDF（2 つ目）を選んでください"
End Sub

Public Sub 添付PDFを外す()
    With ThisWorkbook.Worksheets("文面")
        .Range(ATTACH1_CELL).ClearContents
        .Range(ATTACH2_CELL).ClearContents
    End With
    MsgBox "添付 PDF の指定を外しました（次回の下書きには何も添付されません）。", vbInformation
End Sub

Private Sub PickPdfInto(ByVal cellAddress As String, ByVal title As String)
    Dim ws As Worksheet
    Dim picked As Variant
    Dim startDir As String

    Set ws = ThisWorkbook.Worksheets("文面")

    ' 前回選んだファイルがあれば、そのフォルダーから開く
    startDir = Trim$(CStr(ws.Range(cellAddress).Value))
    If Len(startDir) > 0 Then
        On Error Resume Next
        ChDrive Left$(startDir, 1)
        ChDir Left$(startDir, InStrRev(startDir, "\") - 1)
        On Error GoTo 0
    End If

    picked = Application.GetOpenFilename("PDF ファイル (*.pdf),*.pdf,すべてのファイル (*.*),*.*", 1, title)
    If VarType(picked) = vbBoolean Then Exit Sub        ' キャンセル

    ws.Range(cellAddress).Value = CStr(picked)
    MsgBox "添付ファイルを設定しました。" & vbCrLf & CStr(picked), vbInformation
End Sub
