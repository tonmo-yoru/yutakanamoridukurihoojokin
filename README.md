# yutakanamoridukurihoojokinOption Explicit

'========================
' ユーティリティ
'========================
Private Function PickFolder(ByVal title As String) As String
    Dim dlg As FileDialog
    Set dlg = Application.FileDialog(msoFileDialogFolderPicker)
    
    With dlg
        .title = title
        .AllowMultiSelect = False
        If .Show <> -1 Then
            PickFolder = vbNullString
        Else
            PickFolder = .SelectedItems(1) & Application.PathSeparator
        End If
    End With
End Function

Private Sub SetupPageA4(ByVal ws As Worksheet, _
                        Optional ByVal landscape As Boolean = False, _
                        Optional ByVal fit1page As Boolean = True)
    With ws.PageSetup
        .Zoom = False
        If fit1page Then
            .FitToPagesWide = 1
            .FitToPagesTall = 1
        Else
            .FitToPagesWide = False
            .FitToPagesTall = False
        End If
        .PaperSize = xlPaperA4
        .Orientation = IIf(landscape, xlLandscape, xlPortrait)
    End With
End Sub

Private Sub SetupPagesA4All(ByVal wb As Workbook, _
                            Optional ByVal landscape As Boolean = False, _
                            Optional ByVal fit1page As Boolean = True)
    Dim sh As Worksheet
    For Each sh In wb.Worksheets
        SetupPageA4 sh, landscape, fit1page
    Next
End Sub

Private Sub ExportPdfSheet(ByVal ws As Worksheet, ByVal pdfPath As String)
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard
End Sub

Private Function DesktopPath() As String
    DesktopPath = CreateObject("WScript.Shell").SpecialFolders("Desktop") & Application.PathSeparator
End Function

' ファイル名に使えない文字を安全化
Private Function SafeFileName(ByVal s As String) As String
    Dim bad As Variant, i As Long
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For i = LBound(bad) To UBound(bad)
        s = Replace$(s, bad(i), " ")
    Next
    SafeFileName = Trim$(s)
End Function

Private Function ToZenkakuDigits(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        Select Case ch
            Case "0" To "9"
                out = out & ChrW$(&HFF10 + AscW(ch) - AscW("0"))   '０～９
            Case "-"  ' 半角ハイフン→全角
                out = out & "－"
            Case Else
                out = out & ch
        End Select
    Next
    ToZenkakuDigits = out
End Function

'========================
' 入力反映
'========================
Private Sub 反映()
    On Error GoTo EH
    Application.ScreenUpdating = False
    
    Dim wsIn As Worksheet
    Dim num As Double
    Dim baseAmt As Double
    
    Set wsIn = Sheets("入力")
    num = Val(wsIn.Cells(26, 2).Value)
    
    '【入力シート事業費】
    With wsIn
        .Cells(13, 2).Value = .Cells(7, 2).Value
        .Cells(18, 2).Value = .Cells(7, 2).Value
        
        If .Cells(26, 2).Value = "" Then
            .Cells(28, 2).Value = ""
            .Cells(4, 6).Value = ""
            GoTo AA
        End If
        
        ' 15%計算は1回だけ
        baseAmt = WorksheetFunction.RoundDown(CDbl(num) * .Cells(12, 2).Value * 0.15, -3)
        .Cells(28, 2).Value = baseAmt
        
        With .Cells(4, 6)
            If .Cells(28, 2).Value < .Cells(4, 5).Value Then
                .Value = "15%以上の金額です"
                .Font.Color = RGB(255, 0, 0)
            ElseIf .Cells(28, 2).Value > .Cells(4, 5).Value Then
                .Value = "15%以内ＯＫ"
                .Font.Color = RGB(0, 0, 0)
            Else
                .Value = ""
                .Font.Color = RGB(0, 0, 0)
            End If
        End With
    End With

AA:
    With wsIn
        '【決定通知入力】
        With Sheets("決定通知")
            .Cells(5, 13).Value = wsIn.Cells(2, 5).Value
            .Cells(6, 13).Value = Format$(wsIn.Cells(3, 5).Value, "ggge年m月d日")
            .Cells(9, 2).Value = wsIn.Cells(4, 2).Value
            .Cells(10, 2).Value = wsIn.Cells(5, 2).Value
            .Cells(17, 2).Value = _
                Format$(wsIn.Cells(2, 2).Value, "ggge年m月d日") & _
                "付けで申請のあった令和7年度" & wsIn.Cells(6, 2).Value & _
                "については、補助金" & Format$(wsIn.Cells(4, 5).Value, "#,###0") & _
                "円 を交付することに決定したので、同条例６条の規定により通知する。"
            .Cells(22, 2).Value = _
                "1　補助金等の交付の対象となる事業は、" & _
                Format$(wsIn.Cells(2, 2).Value, "ggge年m月d日") & _
                "付けで申請のあった令和7年度森林再生支援事業とし、その内容及び交付額は別紙内訳書記載のとおりである。"
        End With
        
        '【調書】
        With Sheets("調書")
            .Cells(5, 7).Value = .Parent.Sheets("入力").Cells(3, 2).Value
            .Cells(6, 7).Value = wsIn.Cells(4, 2).Value & wsIn.Cells(5, 2).Value
            .Cells(7, 6).Value = wsIn.Cells(7, 2).Value
            .Cells(7, 12).Value = wsIn.Cells(7, 2).Value
            .Cells(9, 9).Value = wsIn.Cells(4, 5).Value
            .Cells(32, 9).Value = wsIn.Cells(4, 5).Value
            .Cells(36, 2).Value = _
                "　よって補助金等交付決定(内定)額一金" & _
                Format$(wsIn.Cells(4, 5).Value, "#,###0") & _
                "円を交付することについてよろしいか伺います。"
            .Cells(40, 3).Value = Format$(wsIn.Cells(3, 5).Value, "ggge年m月d日")
            .Cells(42, 11).Value = Right$(wsIn.Cells(13, 5).Value, 8)
            .Cells(4, 6).Value = "令和7年度" & wsIn.Cells(6, 2).Value
        End With
        
        '【実績報告書】
        With Sheets("実績報告")
            .Cells(3, 23).Value = Format$(wsIn.Cells(23, 2).Value, "ggge年m月d日")
            .Cells(6, 22).Value = wsIn.Cells(3, 2).Value
            .Cells(7, 22).Value = wsIn.Cells(4, 2).Value
            .Cells(8, 22).Value = wsIn.Cells(5, 2).Value
            .Cells(12, 2).Value = _
                "　" & Format$(wsIn.Cells(3, 5).Value, "ggge年m月d日") & "付、" & _
                wsIn.Cells(2, 5).Value & _
                "により補助金等の決定を受けました下記事業の実績について、補助金等の適正に関する条例第１１条第２項の規定により次のとおり報告します。"
            .Cells(16, 6).Value = wsIn.Cells(6, 2).Value
            .Cells(19, 4).Value = wsIn.Cells(11, 2).Value
            .Cells(19, 16).Value = wsIn.Cells(11, 2).Value
            .Cells(19, 9).Value = wsIn.Cells(12, 2).Value
            .Cells(19, 19).Value = wsIn.Cells(12, 2).Value
            .Cells(19, 12).Value = Format$(wsIn.Cells(4, 5).Value, "#,###0") & "円"
            .Cells(19, 22).Value = Format$(wsIn.Cells(4, 5).Value, "#,###0") & "円"
            .Cells(25, 9).Value = Format$(wsIn.Cells(19, 2).Value, "ggge年m月d日")
            .Cells(26, 9).Value = Format$(wsIn.Cells(20, 2).Value, "ggge年m月d日")
            .Cells(27, 9).Value = Format$(wsIn.Cells(3, 5).Value, "ggge年m月d日")
            .Cells(28, 9).Value = Format$(wsIn.Cells(4, 5).Value, "#,###0") & "円"
        End With
        
        '【確定通知】（文書番号は全角数字・全角ハイフンに統一）
        With Sheets("確定通知")
            With .Cells(2, 24)
                .NumberFormat = "@"
                .Value = ToZenkakuDigits(CStr(wsIn.Cells(7, 5).Text))
            End With
            .Cells(3, 24).Value = Format$(wsIn.Cells(8, 5).Value, "ggge年m月d日")
            .Cells(5, 3).Value = wsIn.Cells(4, 2).Value
            .Cells(7, 3).Value = wsIn.Cells(5, 2).Value
            .Cells(32, 15).Value = Format$(wsIn.Cells(4, 5).Value, "#,###0") & "円"
        End With
        
        '【検査報告書】
        With Sheets("検査報告書")
            .Cells(3, 11).Value = Format$(wsIn.Cells(12, 5).Value, "ggge年m月d日")
            .Cells(17, 7).Value = wsIn.Cells(6, 2).Value
            .Cells(18, 7).Value = wsIn.Cells(24, 2).Value
            .Cells(20, 7).Value = wsIn.Cells(4, 2).Value
            .Cells(21, 7).Value = wsIn.Cells(5, 2).Value
            .Cells(24, 7).Value = _
                Format$(wsIn.Cells(19, 2).Value, "ggge年m月d日") & " ～ " & _
                Format$(wsIn.Cells(20, 2).Value, "ggge年m月d日")
            .Cells(26, 7).Value = Format$(wsIn.Cells(12, 5).Value, "ggge年m月d日")
            .Cells(28, 7).Value = Format$(wsIn.Cells(12, 5).Value, "ggge年m月d日")
            .Cells(30, 7).Value = wsIn.Cells(13, 5).Value
            .Cells(32, 7).Value = wsIn.Cells(7, 2).Value
            .Cells(34, 7).Value = wsIn.Cells(7, 2).Value
            .Cells(36, 7).Value = wsIn.Cells(4, 5).Value
        End With
        
        '【検査内容】
        With Sheets("検査内容")
            .Cells(8, 3).Value = wsIn.Cells(12, 2).Value
            .Cells(19, 2).Value = wsIn.Cells(11, 2).Value
            .Cells(19, 5).Value = wsIn.Cells(12, 2).Value
            .Cells(21, 5).Value = wsIn.Cells(7, 2).Value
            .Cells(22, 5).Value = wsIn.Cells(4, 5).Value
            .Cells(32, 6).Value = wsIn.Cells(14, 5).Value
        End With
        
        '【検査写真】
        With Sheets("検査写真")
            .Cells(7, 6).Value = "事業主体：" & wsIn.Cells(4, 2).Value
            .Cells(8, 6).Value = wsIn.Cells(5, 2).Value
            .Cells(18, 6).Value = "事業主体：" & wsIn.Cells(4, 2).Value
            .Cells(19, 6).Value = wsIn.Cells(5, 2).Value
            .Cells(10, 6).Value = "検査日：" & Format$(wsIn.Cells(12, 5).Value, "ggge年m月d日")
            .Cells(21, 6).Value = "検査日：" & Format$(wsIn.Cells(12, 5).Value, "ggge年m月d日")
        End With
        
        '【検査看板】
        With Sheets("看板")
            .Cells(15, 6).Value = "　 " & wsIn.Cells(4, 2).Value
            .Cells(23, 6).Value = "　 " & wsIn.Cells(71, 3).Value
            .Cells(31, 6).Value = "　 " & Format$(wsIn.Cells(12, 5).Value, "ggge年m月d日")
        End With
        
        '【請求書】
        With Sheets("請求書")
            .Cells(15, 9).Value = "住所　 " & wsIn.Cells(3, 2).Value
            .Cells(16, 9).Value = "氏名　 " & wsIn.Cells(4, 2).Value
            .Cells(17, 9).Value = "氏名　 " & wsIn.Cells(5, 2).Value
            .Cells(22, 6).Value = Format$(wsIn.Cells(4, 5).Value, "#,###0") & "　－"
            .Cells(24, 6).Value = "　￥　 " & Format$(wsIn.Cells(4, 5).Value, "#,###0") & " 　　－"
            .Cells(26, 6).Value = "　￥　 " & Format$(wsIn.Cells(4, 5).Value, "#,###0") & " 　　－"
            .Cells(32, 4).Value = _
                Format$(wsIn.Cells(3, 5).Value, "ggge年m月d日") & _
                "付" & wsIn.Cells(2, 5).Value & "　による補助金等"
        End With
    End With

Done:
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.ScreenUpdating = True
    ' サイレント失敗
End Sub

'========================
' データセット
'========================
Private Sub SetData(ByVal rowNum As Long)
    Dim ws As Worksheet
    Dim src As Variant
    
    Set ws = Sheets("入力")
    ' 横1×3を取得（A～C）
    src = ws.Range(ws.Cells(rowNum, 1), ws.Cells(rowNum, 3)).Value
    ' 縦3×1にTransposeして B3:B5 へ
    ws.Range(ws.Cells(3, 2), ws.Cells(5, 2)).Value = Application.Transpose(src)
    反映
End Sub

'========================
' PDF出力共通ルーチン
'========================
Private Sub ExportSingleSheetPdf(ByVal srcWs As Worksheet, _
                                 ByVal pdfPath As String, _
                                 Optional ByVal landscape As Boolean = False)
    Dim wb As Workbook
    srcWs.Copy
    Set wb = ActiveWorkbook
    With wb
        SetupPageA4 .Sheets(1), landscape, True
        ExportPdfSheet .Sheets(1), pdfPath
        .Close SaveChanges:=False
    End With
End Sub

'========================
' ボタン：保存系
'========================
Private Sub 確定通知_Click()
    On Error GoTo EH
    Application.ScreenUpdating = False
    
    Dim ws As Worksheet
    Dim folder As String
    Dim pdfPath As String
    
    Set ws = ThisWorkbook.Sheets("確定通知")
  '  folder = PickFolder("保存先フォルダを選択してください")
   ' If Len(folder) = 0 Then GoTo Done
    
    pdfPath = DesktopPath & "確定通知.pdf"
    ExportSingleSheetPdf ws, pdfPath, False
    
Done:
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.ScreenUpdating = True
End Sub

Private Sub 決定通知_Click()
    On Error GoTo EH
    Application.ScreenUpdating = False
    
    Dim ws1 As Worksheet
    Dim ws2 As Worksheet
    Dim folder As String
    Dim pdfDecide As String      ' 決定通知 単独
    Dim pdfBoth As String        ' 決定通知+調書
    Dim wbNew As Workbook
    Dim sh As Worksheet
    Dim Jigyo As String
    
    Set ws1 = ThisWorkbook.Sheets("決定通知")
    Set ws2 = ThisWorkbook.Sheets("調書")
    
    
' 事業名を取得
    Jigyo = ThisWorkbook.Worksheets("入力").Cells(11, 2).Value

    ' 事業別処理
    Select Case Jigyo
        Case "伐採地への植栽"
            再造林_Click
        Case "植栽地の下刈り"
            下刈り_Click
        Case "天然林の更新伐"
            更新伐_Click
        Case "森林作業道整備"
            作業道_Click
        Case Else
            ' 想定外の事業名の場合は抜ける等、お好みで
            ' MsgBox "想定外の事業名です。", vbExclamation
    End Select
    
    
    ' ★ 保存先をデスクトップ固定にする
    folder = DesktopPath          ' "C:\Users\...\Desktop\" 相当
    pdfDecide = folder & "決定通知.pdf"
    pdfBoth = folder & "決定通知・調書.pdf"
    
    ' ① 決定通知のみ PDF 出力
    ExportSingleSheetPdf ws1, pdfDecide, False
    
    ' ② 決定通知+調書 を 1つのPDFにまとめて出力
    Set wbNew = Workbooks.Add(xlWBATWorksheet) ' 1枚のみ
    
    ws1.Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    wbNew.Sheets(wbNew.Sheets(wbNew.Sheets.Count).Index).Name = "決定通知"
    
    ws2.Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    wbNew.Sheets(wbNew.Sheets(wbNew.Sheets.Count).Index).Name = "調書"
    
    ' 初期シート削除
    Application.DisplayAlerts = False
    For Each sh In wbNew.Worksheets
        If sh.Name <> "決定通知" And sh.Name <> "調書" Then
            sh.Delete
        End If
    Next
    Application.DisplayAlerts = True
    
    ' A4縦1ページに収まるよう設定
    SetupPagesA4All wbNew, False, True
    
    ' ブック全体（2シート）を1つのPDFとして出力
    wbNew.ExportAsFixedFormat Type:=xlTypePDF, _
                              Filename:=pdfBoth, _
                              Quality:=xlQualityStandard
    
    wbNew.Close SaveChanges:=False
    
Done:
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.ScreenUpdating = True
End Sub

Private Sub 検査出力_Click()
    On Error GoTo EH
    Application.ScreenUpdating = False
    
    Dim pdfPath As String
    Dim ws As Worksheet
    Dim wbCopy As Workbook
    
    pdfPath = DesktopPath & "検査看板.pdf"
    
    ' 3シートのレイアウト調整のみ（保存なし）
    ThisWorkbook.Sheets(Array("検査報告書", "検査内容", "検査写真")).Copy
    Set wbCopy = ActiveWorkbook
    With wbCopy
        SetupPagesA4All wbCopy, False, True
        .Close SaveChanges:=False
    End With
    
    ' 看板PDF（A4横）
    Set ws = ThisWorkbook.Sheets("看板")
    SetupPageA4 ws, True, True
    ExportPdfSheet ws, pdfPath
    
    GoTo Done
EH:
    ' サイレント
Done:
    Application.ScreenUpdating = True
End Sub

Private Sub 実績報告_Click()
    On Error GoTo EH
    Application.ScreenUpdating = False
    
    Dim ws As Worksheet
    Dim folder As String
    Dim pdfPath As String
    
    Set ws = ThisWorkbook.Sheets("実績報告")
    folder = PickFolder("保存先フォルダを選択してください")
    If Len(folder) = 0 Then GoTo Done
    
    pdfPath = folder & "実績報告.pdf"
    ExportSingleSheetPdf ws, pdfPath, True   ' 横向き
    
Done:
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.ScreenUpdating = True
End Sub

Private Sub 請求書_Click()
    On Error GoTo EH
    Application.ScreenUpdating = False
    
    Dim ws As Worksheet
    Dim inWs As Worksheet
    Dim orgName As String
    Dim folder As String
    Dim pdfPath As String
    
    Set ws = ThisWorkbook.Sheets("請求書")
    Set inWs = ThisWorkbook.Sheets("入力")
    
    ' 経営体名は 入力!B4
    orgName = SafeFileName(CStr(inWs.Cells(4, 2).Value))
    If Len(orgName) = 0 Then orgName = "無名"
    
    
   pdfPath = DesktopPath & "請求書_" & orgName & ".pdf"
    ExportSingleSheetPdf ws, pdfPath, False
    
Done:
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.ScreenUpdating = True
End Sub

'========================
' ボタン：データ行ショートカット
'========================
Private Sub 仙北西_Click():   SetData 50: End Sub
Private Sub 仙北東_Click():   SetData 51: End Sub
Private Sub 門脇_Click():     SetData 52: End Sub
Private Sub 協和土建_Click(): SetData 53: End Sub
Private Sub 佐々木林業_Click(): SetData 54: End Sub
Private Sub 田澤林業_Click(): SetData 55: End Sub
Private Sub 藤澤林業_Click(): SetData 56: End Sub
Private Sub ササリン_Click(): SetData 57: End Sub
Private Sub 伊東農園_Click(): SetData 58: End Sub
Private Sub グリーン_Click(): SetData 59: End Sub
Private Sub サンワーク_Click(): SetData 60: End Sub

'========================
' 種別ごとのセット（再造林/下刈り/更新伐/作業道）
'========================
Private Sub SetTypeRow(ByVal baseRow As Long, ByVal noteText As String, ByVal note15or10 As String)
    Dim wsIn As Worksheet
    Set wsIn = Sheets("入力")
    
    ' 共通転記
    With Sheets("確定通知")
        .Cells(26, 12).Value = wsIn.Cells(baseRow, 1).Value
    End With
    
    With Sheets("検査内容")
        .Cells(8, 2).Value = wsIn.Cells(baseRow, 1).Value
        .Cells(8, 6).Value = wsIn.Cells(baseRow, 6).Value
    End With
    
    With Sheets("検査写真")
        .Cells(2, 6).Value = wsIn.Cells(63, 7).Value & vbLf & wsIn.Cells(baseRow, 7).Value
        .Cells(13, 6).Value = wsIn.Cells(63, 7).Value & vbLf & wsIn.Cells(baseRow, 7).Value
    End With
    
    With Sheets("看板")
        .Cells(2, 2).Value = wsIn.Cells(baseRow, 8).Value & vbLf & "（豊かな森づくり推進事業）"
    End With
    
    wsIn.Cells(6, 2).Value = wsIn.Cells(baseRow, 2).Value
    wsIn.Cells(8, 2).Value = wsIn.Cells(baseRow, 4).Value
    wsIn.Cells(11, 2).Value = wsIn.Cells(baseRow, 3).Value
    
    With Sheets("調書")
        .Cells(9, 12).Value = wsIn.Cells(baseRow, 10).Value
        .Cells(15, 3).Value = note15or10
        .Cells(18, 4).Value = noteText
        .Cells(32, 12).Value = wsIn.Cells(baseRow, 10).Value
    End With
    
    With Sheets("請求書")
        .Cells(30, 3).Value = "令和7年度　豊かな森づくり推進事業　" & wsIn.Cells(baseRow, 1).Value & "補助金"
    End With
    
    反映
End Sub

Private Sub 再造林_Click()
    SetTypeRow 64, _
        " 人工林の再生を図ることで守り継いだ里山林の好循環利用を推進し、森林の公益的機能の持続的な発揮につながる。", _
        "※事業費の15％ … 採用した秋田県造林補助事業標準単価×" & Sheets("入力").Cells(12, 2).Value & "ha ×15％"
End Sub

Private Sub 下刈り_Click()
    SetTypeRow 65, _
        " 森林の下刈りを実施し、森林保全の循環利用を図る", _
        "※事業費の15％ … 採用した秋田県造林補助事業標準単価×" & Sheets("入力").Cells(12, 2).Value & "ha ×15％"
End Sub

Private Sub 更新伐_Click()
    SetTypeRow 66, _
        " ナラ枯れ被害が確認された森林の整備を促進し、森林整備の促進、災害の未然防止を図る", _
        "※事業費の10％ … 採用した秋田県造林補助事業標準単価×" & Sheets("入力").Cells(12, 2).Value & "ha ×10％" & vbLf & _
        "(上限額：10万円/ha)"
End Sub

Private Sub 作業道_Click()
    SetTypeRow 67, _
        " 森林作業道の整備を促進し、森林整備の促進、災害の未然防止を図る", _
        "※事業費の10％ … 秋田県造林補助事業標準単価×" & Sheets("入力").Cells(12, 2).Value & "m ×10％" & vbLf & _
        "(国・県の補助金交付を受けていないこと　※ha当たり150ｍを超えた延長を補助)"
End Sub

'========================
' 担当者ショートカット
'========================
Private Sub 朋之_Click()
    With Sheets("入力")
        .Cells(13, 5).Value = .Cells(72, 2).Value
    End With
    反映
End Sub

Private Sub 福田_Click()
    With Sheets("入力")
        .Cells(13, 5).Value = .Cells(73, 2).Value
    End With
    反映
End Sub

Private Sub 反映Button_Click()
    反映
End Sub

