Attribute VB_Name = "MailDraftCreator"
Option Explicit

'==============================================================================
' Outlook 下書きメール作成
'
'   シート「Sheet1」の見出し行（2 行目）の下から、空行に当たるまで 1 行ずつ
'   Outlook(classic) の下書きメールを作成します（送信はしません）。
'
'   列は見出しの文字（工種／会社名／担当者／メールアドレス）で探します。
'   見出しが見つからないときは従来どおり B=工種 C=会社名 D=担当者 E=メールアドレス とみなします。
'
'   件名と本文はシート「文面」から取得します。
'     B1 … 件名（全メール共通）
'     B3 … 本文テンプレート。【会社名】【担当者名】【工種】が各行の内容に置き換わります
'           担当者名が「御中」のときは、会社名と同じ行に「会社名　御中」と続けます
'     B36 / B38 … 全メールに添付する PDF のパス（最大 2 つ。空欄なら添付しない）
'
'   すべての行を先に点検し、不備があれば下書きを 1 通も作らずに中止します
'   （途中で止まって一部だけ作られ、やり直しで重複する、ということが起きないように）。
'==============================================================================

' 添付 PDF のパスを書くセル（シート「文面」）。AttachmentPicker と同じ値にしておくこと
Private Const ATTACH_CELL_1 As String = "B36"
Private Const ATTACH_CELL_2 As String = "B38"

Private Const HEADER_ROW As Long = 2

Public Sub Outlook下書きメール作成()
    Const OL_MAIL_ITEM As Long = 0

    Dim wsData As Worksheet
    Dim wsText As Worksheet
    Dim outlookApp As Object
    Dim mailItem As Object
    Dim subjectText As String
    Dim bodyTemplate As String
    Dim bodyText As String
    Dim rowNo As Long
    Dim lastRow As Long
    Dim createdCount As Long
    Dim attachPaths(1 To 2) As String
    Dim attachCount As Long
    Dim i As Long
    Dim colWork As Long, colCompany As Long, colPerson As Long, colMail As Long
    Dim n As Long
    Dim companies() As String, persons() As String, works() As String, toList() As String

    On Error GoTo ErrorHandler

    ' メール作成に使用する入力シートと文面シートを取得します。
    Set wsData = ThisWorkbook.Worksheets("Sheet1")
    Set wsText = ThisWorkbook.Worksheets("文面")

    ' 全メール共通の件名と本文テンプレートをシート「文面」から取得します。
    subjectText = CStr(wsText.Range("B1").Value)
    bodyTemplate = CStr(wsText.Range("B3").Value)

    ' 共通項目が未設定の場合は、下書きを作らず処理を中止します。
    If Len(TrimAll(subjectText)) = 0 Then
        MsgBox "シート「文面」のセルB1に件名がありません。処理を中止します。", vbExclamation
        Exit Sub
    End If
    If Len(TrimAll(bodyTemplate)) = 0 Then
        MsgBox "シート「文面」のセルB3に本文がありません。処理を中止します。", vbExclamation
        Exit Sub
    End If

    ' 全メールに添付する PDF（最大 2 つ）を確認します。
    attachCount = 0
    For i = 1 To 2
        Dim attachPath As String
        attachPath = CStr(wsText.Range(IIf(i = 1, ATTACH_CELL_1, ATTACH_CELL_2)).Value)
        attachPath = TrimAll(Replace(attachPath, """", ""))            ' 「パスのコピー」の引用符を外す
        If Len(attachPath) > 0 Then
            If InStr(attachPath, "*") > 0 Or InStr(attachPath, "?") > 0 Or Not FileExists(attachPath) Then
                MsgBox "添付ファイルが見つかりません。処理を中止します（下書きは作っていません）。" & vbCrLf & attachPath & vbCrLf & vbCrLf & _
                       "シート「文面」の添付PDF" & i & "（セル" & IIf(i = 1, ATTACH_CELL_1, ATTACH_CELL_2) & "）を確認してください。", vbExclamation
                Exit Sub
            End If
            attachCount = attachCount + 1
            attachPaths(attachCount) = attachPath
        End If
    Next i

    ' 見出しから列を決めます（見つからなければ B..E）。
    colWork = FindHeaderColumn(wsData, "工種", 2)
    colCompany = FindHeaderColumn(wsData, "会社名", 3)
    If colCompany = 3 And FindHeaderColumn(wsData, "業者", 0) > 0 Then colCompany = FindHeaderColumn(wsData, "業者", 3)
    colPerson = FindHeaderColumn(wsData, "担当者", 4)
    colMail = FindHeaderColumn(wsData, "メールアドレス", 5)

    ' すべての行を先に点検して、送信先情報を集めます（不備があればここで中止）。
    lastRow = wsData.Cells(wsData.Rows.Count, colCompany).End(xlUp).Row
    If lastRow <= HEADER_ROW Then
        MsgBox "シート「Sheet1」にデータがありません。先に「業者を1行に集約」を押してください。", vbExclamation
        Exit Sub
    End If
    ReDim companies(1 To lastRow): ReDim persons(1 To lastRow): ReDim works(1 To lastRow): ReDim toList(1 To lastRow)
    n = 0
    For rowNo = HEADER_ROW + 1 To lastRow
        If IsInputRowBlank(wsData, rowNo, colWork, colCompany, colPerson, colMail) Then Exit For

        n = n + 1
        companies(n) = TrimAll(CStr(wsData.Cells(rowNo, colCompany).Value))
        persons(n) = TrimAll(CStr(wsData.Cells(rowNo, colPerson).Value))
        toList(n) = NormalizeMailAddresses(CStr(wsData.Cells(rowNo, colMail).Value))
        works(n) = TrimAll(CStr(wsData.Cells(rowNo, colWork).Value))

        If Len(companies(n)) = 0 Then
            MsgBox "シート「Sheet1」の" & ColumnLetter(colCompany) & rowNo & "に会社名がありません。処理を中止します（下書きは作っていません）。", vbExclamation
            Exit Sub
        End If
        If Len(persons(n)) = 0 Then
            MsgBox "シート「Sheet1」の" & ColumnLetter(colPerson) & rowNo & "に担当者名がありません（会社宛てなら「御中」と入れてください）。処理を中止します（下書きは作っていません）。", vbExclamation
            Exit Sub
        End If
        If Len(toList(n)) = 0 Then
            MsgBox "シート「Sheet1」の" & ColumnLetter(colMail) & rowNo & "（" & companies(n) & "）にメールアドレスがありません。処理を中止します（下書きは作っていません）。", vbExclamation
            Exit Sub
        End If
        If Len(works(n)) = 0 Then
            MsgBox "シート「Sheet1」の" & ColumnLetter(colWork) & rowNo & "に工種がありません。処理を中止します（下書きは作っていません）。", vbExclamation
            Exit Sub
        End If
    Next rowNo

    If n = 0 Then
        MsgBox "シート「Sheet1」の" & (HEADER_ROW + 1) & "行目にデータがありません。先に「業者を1行に集約」を押してください。", vbExclamation
        Exit Sub
    End If

    ' 起動済みのOutlook(classic)を操作するためのアプリケーションオブジェクトを取得します。
    Set outlookApp = GetOutlookApplication()
    If outlookApp Is Nothing Then
        MsgBox "Outlook(classic)が起動していません。Outlook(classic)を起動してから、再度マクロを実行してください。", vbCritical
        Exit Sub
    End If

    ' 1 行ずつ下書きを作成します。
    For i = 1 To n
        ' 本文テンプレート内の差し込み文字を、対象行の内容で置き換えます。
        bodyText = bodyTemplate
        bodyText = Replace(bodyText, "【会社名】", companies(i))

        ' 担当者名が「御中」の場合は、前の改行を全角スペースに変えて同じ行に続けます。
        If persons(i) = "御中" Then
            bodyText = Replace(bodyText, vbCrLf & "【担当者名】", "　【担当者名】")
            bodyText = Replace(bodyText, vbCr & "【担当者名】", "　【担当者名】")
            bodyText = Replace(bodyText, vbLf & "【担当者名】", "　【担当者名】")
        End If

        bodyText = Replace(bodyText, "【担当者名】", persons(i))
        bodyText = Replace(bodyText, "【工種】", works(i))

        ' Outlookにメールを1件作成し、送信せず下書きとして保存します。
        Set mailItem = outlookApp.CreateItem(OL_MAIL_ITEM)
        With mailItem
            .To = toList(i)
            .Subject = subjectText
            .Body = bodyText
            Dim a As Long
            For a = 1 To attachCount
                .Attachments.Add attachPaths(a)
            Next a
            .Save
        End With

        createdCount = createdCount + 1
    Next i

    MsgBox createdCount & "件のメールをOutlookの下書きに保存しました。" & vbCrLf & _
           IIf(attachCount > 0, "添付ファイル：" & attachCount & " 件" & vbCrLf, "") & _
           "メール送信は実行していません。", vbInformation
    Exit Sub

ErrorHandler:
    ' 想定外のエラーが出た場合も、どこまで作られたかが分かるように表示します。
    MsgBox "下書きメール作成中にエラーが発生しました。" & vbCrLf & _
           Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
           "ここまでに " & createdCount & " 件の下書きを作成済みです" & _
           IIf(i >= 1 And i <= n, "（" & companies(i) & " の作成中に停止）", "") & "。" & vbCrLf & _
           "やり直すときは、Outlookの下書きに作成済みのものが残っていないか確認してください。", vbCritical
End Sub

' 見出し行（HEADER_ROW）から文字列が一致する列番号を返す。見つからなければ fallback を返す
Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal headerText As String, ByVal fallback As Long) As Long
    Dim lastCol As Long, c As Long
    lastCol = ws.Cells(HEADER_ROW, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        If TrimAll(Replace(Replace(CStr(ws.Cells(HEADER_ROW, c).Value), vbLf, ""), vbCr, "")) = headerText Then
            FindHeaderColumn = c
            Exit Function
        End If
    Next c
    FindHeaderColumn = fallback
End Function

Private Function ColumnLetter(ByVal col As Long) As String
    ColumnLetter = Split(Cells(1, col).Address(True, False), "$")(0)
End Function

' 前後の半角・全角スペースを除く
Private Function TrimAll(ByVal s As String) As String
    s = Replace(s, "　", " ")
    s = Replace(s, vbTab, " ")
    TrimAll = Trim$(s)
End Function

' ファイルの存在確認（Unicode のファイル名にも対応。使えない環境では Dir で判定）
Private Function FileExists(ByVal path As String) As Boolean
    Dim fso As Object
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso Is Nothing Then
        FileExists = fso.FileExists(path)
        Exit Function
    End If
    FileExists = (Dir(path) <> "" And Right$(path, 1) <> "\")
    On Error GoTo 0
End Function

Private Function GetOutlookApplication() As Object
    ' 起動済みのOutlookだけを取得します。VBAからOutlookの自動起動は行いません。
    On Error Resume Next
    Set GetOutlookApplication = GetObject(, "Outlook.Application")
    On Error GoTo 0
End Function

Private Function IsInputRowBlank(ByVal ws As Worksheet, ByVal rowNo As Long, _
                                 ByVal c1 As Long, ByVal c2 As Long, ByVal c3 As Long, ByVal c4 As Long) As Boolean
    ' 送信先情報の対象列がすべて空なら、入力行の終わりと判断します。
    IsInputRowBlank = _
        Len(TrimAll(CStr(ws.Cells(rowNo, c1).Value))) = 0 And _
        Len(TrimAll(CStr(ws.Cells(rowNo, c2).Value))) = 0 And _
        Len(TrimAll(CStr(ws.Cells(rowNo, c3).Value))) = 0 And _
        Len(TrimAll(CStr(ws.Cells(rowNo, c4).Value))) = 0
End Function

Private Function NormalizeMailAddresses(ByVal rawText As String) As String
    ' セル内改行やカンマ・セミコロン（全角含む）区切りの宛先を、Outlook用のセミコロン区切りに整えます。
    Dim normalized As String
    Dim parts() As String
    Dim part As Variant
    Dim result As String

    normalized = Replace(rawText, vbCrLf, vbLf)
    normalized = Replace(normalized, vbCr, vbLf)
    normalized = Replace(normalized, ";", vbLf)
    normalized = Replace(normalized, "；", vbLf)
    normalized = Replace(normalized, ",", vbLf)
    normalized = Replace(normalized, "，", vbLf)
    normalized = Replace(normalized, "、", vbLf)
    normalized = Replace(normalized, "／", vbLf)
    normalized = Replace(normalized, "　", vbLf)
    normalized = Replace(normalized, " ", vbLf)

    parts = Split(normalized, vbLf)
    For Each part In parts
        If Len(Trim$(CStr(part))) > 0 Then
            If Len(result) > 0 Then
                result = result & "; "
            End If
            result = result & Trim$(CStr(part))
        End If
    Next part

    NormalizeMailAddresses = result
End Function
