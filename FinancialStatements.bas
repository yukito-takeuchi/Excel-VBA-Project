Attribute VB_Name = "FinancialStatements"
Option Explicit

'================================================================================
' Excel 財務諸表作成自動化（PL・BS）
' テンプレート複製 → データ転記 → リネーム を一括実行
'================================================================================

'--- シート名（環境に合わせて変更） ---
Private Const WS_INPUT As String = "Input"
Private Const WS_TEMPLATE_PL As String = "Template_PL"
Private Const WS_TEMPLATE_BS As String = "Template_BS"

'--- 転記マッピング: Input側の列（A=1, B=2, ...）---
' Inputシートのレイアウトに合わせて変更してください
Private Const COL_ACCOUNT As Long = 1      ' 勘定科目
Private Const COL_AMOUNT As Long = 2       ' 金額
Private Const COL_TARGET_MONTH As Long = 3 ' 対象月（任意）

'--- リネーム用 ---
Private Const PREFIX_PL As String = "PL_"
Private Const PREFIX_BS As String = "BS_"
Private Const RENAME_SEPARATOR As String = "_"

'--- メッセージ ---
Private Const MSG_COMPLETE As String = "PL・BSの作成が完了しました。"
Private Const MSG_OVERWRITE As String = "同名のシートが既に存在します。上書きしますか？"
Private Const MSG_CANCEL As String = "処理をキャンセルしました。"
Private Const MSG_ERR_SHEET As String = "シートが見つかりません: "
Private Const MSG_ERR_GENERAL As String = "エラーが発生しました: "

'--- 名前付き範囲（テンプレート側で定義すること）---
' PL例: "PL_売上高", "PL_売上原価", "PL_当期純利益" など
' BS例: "BS_現金", "BS_売掛金", "BS_純資産" など
' 転記時は Input の勘定科目名とこの名前を対応させて使用

'================================================================================
' メイン処理（実行ボタンから呼び出す）
'================================================================================
Public Sub RunCreateFinancialStatements()
    Dim createdSheets As Collection
    Dim baseName As String
    Dim overwrite As VbMsgBoxResult

    Set createdSheets = New Collection

    On Error GoTo ErrHandler

    ' 対象月などは Input シートの特定セルから取得する想定（要カスタマイズ）
    baseName = GetOutputBaseName()

    ' --- PL 作成 ---
    CreateFromTemplate _
        templateSheetName:=WS_TEMPLATE_PL, _
        newSheetBaseName:=PREFIX_PL & baseName, _
        createdSheets:=createdSheets, _
        overwritePrompt:=overwrite

    ' --- BS 作成 ---
    CreateFromTemplate _
        templateSheetName:=WS_TEMPLATE_BS, _
        newSheetBaseName:=PREFIX_BS & baseName, _
        createdSheets:=createdSheets, _
        overwritePrompt:=overwrite

    ' 転記処理（複製したシートに対して実行）
    TransferDataToSheets createdSheets

    ' 完了メッセージ
    ShowCompleteMessage createdSheets
    Exit Sub

ErrHandler:
    MsgBox MSG_ERR_GENERAL & Err.Description, vbCritical, "エラー"
End Sub

'================================================================================
' 出力シートのベース名を取得（Inputシートの内容に応じて要カスタマイズ）
'================================================================================
Private Function GetOutputBaseName() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(WS_INPUT)
    On Error GoTo 0
    If ws Is Nothing Then
        GetOutputBaseName = Format(Date, "yyyymm")  ' デフォルト: 年月
        Exit Function
    End If
    ' 例: Inputの特定セルに「2025年1月」などがあればそれを返す
    ' GetOutputBaseName = ws.Range("B1").Value
    GetOutputBaseName = Format(Date, "yyyymm")
End Function

'================================================================================
' テンプレートを複製し、同名シートがあれば上書き確認
'================================================================================
Private Sub CreateFromTemplate( _
    ByVal templateSheetName As String, _
    ByVal newSheetBaseName As String, _
    ByRef createdSheets As Collection, _
    ByRef overwritePrompt As VbMsgBoxResult)

    Dim wsTemplate As Worksheet
    Dim wsNew As Worksheet
    Dim finalName As String
    Dim i As Long

    Set wsTemplate = Nothing
    On Error Resume Next
    Set wsTemplate = ThisWorkbook.Worksheets(templateSheetName)
    On Error GoTo 0

    If wsTemplate Is Nothing Then
        MsgBox MSG_ERR_SHEET & templateSheetName, vbExclamation
        Exit Sub
    End If

    finalName = newSheetBaseName
    i = 0
    Do While SheetExists(finalName)
        overwritePrompt = MsgBox(MSG_OVERWRITE & vbCrLf & "シート名: " & finalName, vbYesNoCancel + vbQuestion, "確認")
        If overwritePrompt = vbCancel Then
            MsgBox MSG_CANCEL, vbInformation
            Exit Sub
        End If
        If overwritePrompt = vbYes Then
            Application.DisplayAlerts = False
            ThisWorkbook.Worksheets(finalName).Delete
            Application.DisplayAlerts = True
            Exit Do
        End If
        ' No の場合は別名で作成
        i = i + 1
        finalName = newSheetBaseName & RENAME_SEPARATOR & i
    Loop

    wsTemplate.Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    Set wsNew = ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    wsNew.Name = finalName
    On Error Resume Next
    createdSheets.Add wsNew, finalName
    On Error GoTo 0
End Sub

'================================================================================
' 指定名のシートが存在するか
'================================================================================
Private Function SheetExists(ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    SheetExists = (Err.Number = 0)
    On Error GoTo 0
End Function

'================================================================================
' 複製したシート群へ Input のデータを転記
' 勘定科目と名前付き範囲の対応は、下記のマッピングを環境に合わせて変更すること
'================================================================================
Private Sub TransferDataToSheets(ByRef createdSheets As Collection)
    Dim wsInput As Worksheet
    Dim wsTarget As Worksheet
    Dim i As Long
    Dim lastRow As Long
    Dim accountName As String
    Dim amount As Variant
    Dim rngDest As Range

    On Error Resume Next
    Set wsInput = ThisWorkbook.Worksheets(WS_INPUT)
    On Error GoTo 0
    If wsInput Is Nothing Then Exit Sub

    lastRow = wsInput.Cells(wsInput.Rows.Count, COL_ACCOUNT).End(xlUp).Row
    If lastRow < 2 Then Exit Sub   ' ヘッダー行のみの場合はスキップ

    For i = 1 To createdSheets.Count
        Set wsTarget = createdSheets(i)
        TransferDataFromInputToSheet wsInput, wsTarget, lastRow
    Next i
End Sub

'================================================================================
' Input シートのデータを1シートへ転記
' 名前付き範囲がテンプレート側に定義されていれば、勘定科目名と一致する名前へ書き込む
'================================================================================
Private Sub TransferDataFromInputToSheet(ByRef wsInput As Worksheet, ByRef wsTarget As Worksheet, ByVal lastRow As Long)
    Dim r As Long
    Dim accountName As String
    Dim amount As Variant
    Dim rngDest As Range

    For r = 2 To lastRow
        accountName = Trim(CStr(wsInput.Cells(r, COL_ACCOUNT).Value))
        amount = wsInput.Cells(r, COL_AMOUNT).Value
        If accountName = "" Then GoTo NextRow

        On Error Resume Next
        Set rngDest = wsTarget.Range(accountName)
        If Err.Number = 0 And Not rngDest Is Nothing Then
            rngDest.Value = amount
        End If
        On Error GoTo 0
NextRow:
    Next r
End Sub

'================================================================================
' 完了メッセージ表示
'================================================================================
Private Sub ShowCompleteMessage(ByRef createdSheets As Collection)
    Dim i As Long
    Dim msg As String
    msg = MSG_COMPLETE & vbCrLf & vbCrLf & "作成したシート:"
    For i = 1 To createdSheets.Count
        msg = msg & vbCrLf & " ・" & createdSheets(i).Name
    Next i
    MsgBox msg, vbInformation, "完了"
End Sub
