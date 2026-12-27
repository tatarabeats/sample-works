Attribute VB_Name = "OrderAggregator"
Option Explicit

' ==============================================================================
' 複数CSV自動取り込み・集計・取引先別PDF帳票出力マクロ（自主制作見本）
' 対象: 架空の卸売業務データ（株式会社カゼノハ商事・架空）
' 特徴:
'   - FileSystemObject でフォルダ内の全 CSV を自動走査
'   - 配列処理＋Application.ScreenUpdating = False による高速化
'   - 重複伝票・日付異常・数値異常・欠損行の自動検出とハイライト
'   - 拠点×月別集計表の作成と取引先別PDF帳票の自動出力
' ==============================================================================

Private Const CSV_FOLDER_NAME As String = "csv_in"
Private Const PDF_FOLDER_NAME As String = "pdf_out"
Private Const TAX_RATE As Double = 0.1

Public Sub RunMonthlyOrderAutomation()
    Dim prevCalc As XlCalculation
    On Error GoTo ErrHandler

    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False

    Dim baseDir As String
    baseDir = ThisWorkbook.Path
    If baseDir = "" Then
        MsgBox "ブックを一度保存してから実行してください。", vbExclamation
        GoTo Cleanup
    End If

    Dim csvDir As String, pdfDir As String
    csvDir = baseDir & "\" & CSV_FOLDER_NAME
    pdfDir = baseDir & "\" & PDF_FOLDER_NAME

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(csvDir) Then
        MsgBox "入力フォルダが見つかりません: " & csvDir, vbExclamation
        GoTo Cleanup
    End If
    If Not fso.FolderExists(pdfDir) Then fso.CreateFolder pdfDir

    ' 1. 複数CSVを配列へ一括読み込み
    Dim rawRows As Collection
    Set rawRows = LoadAllCsvFiles(fso, csvDir)
    If rawRows.Count = 0 Then
        MsgBox "取り込み対象のCSVデータがありません。", vbInformation
        GoTo Cleanup
    End If

    ' 2. 整形・重複/異常チェック・集計
    Dim seenIds As Object, branchMonth As Object, clientSum As Object
    Set seenIds = CreateObject("Scripting.Dictionary")
    Set branchMonth = CreateObject("Scripting.Dictionary")
    Set clientSum = CreateObject("Scripting.Dictionary")

    Dim cleanArr() As Variant
    ReDim cleanArr(1 To rawRows.Count + 1, 1 To 10)
    WriteCleanHeader cleanArr

    Dim i As Long, validCount As Long, reviewCount As Long
    For i = 1 To rawRows.Count
        Dim cols As Variant
        cols = rawRows(i)

        Dim fileName As String, orderId As String, rawDate As String
        Dim clientName As String, category As String
        Dim qty As Long, unitPrice As Long, subtotal As Long
        Dim reasons As String, normDate As String

        fileName = Trim$(CStr(cols(0)))
        orderId = UCase$(Trim$(StrConv(CStr(cols(1)), vbNarrow)))
        rawDate = Trim$(StrConv(CStr(cols(2)), vbNarrow))
        clientName = Trim$(StrConv(CStr(cols(3)), vbNarrow))
        category = Trim$(StrConv(CStr(cols(4)), vbNarrow))
        reasons = ""

        If orderId = "" Then
            reasons = AppendReason(reasons, "伝票番号が空")
        ElseIf seenIds.Exists(orderId) Then
            reasons = AppendReason(reasons, "重複伝票（" & seenIds(orderId) & "行目と重複）")
        Else
            seenIds.Add orderId, i + 1
        End If

        normDate = NormalizeDateString(rawDate)
        If normDate = "" Then reasons = AppendReason(reasons, "受注日の形式不正")
        If clientName = "" Then reasons = AppendReason(reasons, "取引先名が空")

        qty = ParsePositiveLong(CStr(cols(5)))
        If qty <= 0 Then reasons = AppendReason(reasons, "数量が1以上の整数でない")

        unitPrice = ParsePositiveLong(CStr(cols(6)))
        If unitPrice <= 0 Then reasons = AppendReason(reasons, "単価が1以上の整数でない")

        If qty > 0 And unitPrice > 0 Then subtotal = qty * unitPrice Else subtotal = 0

        cleanArr(i + 1, 1) = fileName
        cleanArr(i + 1, 2) = orderId
        cleanArr(i + 1, 3) = IIf(normDate <> "", normDate, rawDate)
        cleanArr(i + 1, 4) = clientName
        cleanArr(i + 1, 5) = category
        cleanArr(i + 1, 6) = IIf(qty > 0, qty, CStr(cols(5)))
        cleanArr(i + 1, 7) = IIf(unitPrice > 0, unitPrice, CStr(cols(6)))
        cleanArr(i + 1, 8) = subtotal
        cleanArr(i + 1, 9) = IIf(reasons = "", "正常", "要確認")
        cleanArr(i + 1, 10) = reasons

        If reasons = "" Then
            validCount = validCount + 1
            AccumulateSummary branchMonth, DetectBranch(fileName) & "|" & Left$(normDate, 7), subtotal
            AccumulateSummary clientSum, clientName, subtotal
        Else
            reviewCount = reviewCount + 1
        End If
    Next i

    ' 3. シート出力・フォーマット整形
    OutputCleanSheet cleanArr
    OutputSummarySheet branchMonth
    OutputInvoiceAndPdf clientSum, pdfDir

    MsgBox "処理が完了しました。" & vbCrLf & _
           "正常: " & validCount & "件 / 要確認: " & reviewCount & "件" & vbCrLf & _
           "PDF出力先: " & pdfDir, vbInformation

Cleanup:
    Application.DisplayAlerts = True
    Application.Calculation = prevCalc
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "エラーが発生しました (" & Err.Number & "): " & Err.Description, vbCritical
    Resume Cleanup
End Sub

Private Function LoadAllCsvFiles(ByVal fso As Object, ByVal csvDir As String) As Collection
    Dim result As New Collection
    Dim folder As Object, f As Object
    Set folder = fso.GetFolder(csvDir)

    For Each f In folder.Files
        If LCase$(fso.GetExtensionName(f.Name)) = "csv" Then
            Dim ts As Object
            Set ts = f.OpenAsTextStream(1, -2)
            Dim lineNo As Long: lineNo = 0
            Do While Not ts.AtEndOfStream
                Dim lineText As String
                lineText = ts.ReadLine
                lineNo = lineNo + 1
                If lineNo > 1 And Trim$(lineText) <> "" Then
                    Dim parts() As String
                    parts = Split(lineText, ",")
                    If UBound(parts) >= 6 Then
                        result.Add Array(f.Name, parts(1), parts(2), parts(3), parts(4), parts(5), parts(6))
                    End If
                End If
            Loop
            ts.Close
        End If
    Next f
    Set LoadAllCsvFiles = result
End Function

Private Sub OutputCleanSheet(ByRef arr() As Variant)
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet("整形データ")
    ws.Cells.Clear
    ws.Range("A1").Resize(UBound(arr, 1), UBound(arr, 2)).Value = arr
    ws.Rows(1).Font.Bold = True
    ws.Range("F2:H" & UBound(arr, 1)).NumberFormat = "#,##0"

    Dim r As Long
    For r = 2 To UBound(arr, 1)
        If arr(r, 9) = "要確認" Then
            ws.Range(ws.Cells(r, 1), ws.Cells(r, 10)).Interior.Color = RGB(254, 243, 199)
        End If
    Next r
    ws.Columns.AutoFit
End Sub

Private Sub OutputSummarySheet(ByVal branchMonth As Object)
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet("拠点月別集計")
    ws.Cells.Clear
    ws.Range("A1:E1").Value = Array("拠点", "対象月", "正常件数", "税抜合計（円）", "税込合計（円）")
    ws.Rows(1).Font.Bold = True

    Dim keys As Variant, k As Variant, r As Long
    keys = branchMonth.Keys
    r = 2
    For Each k In keys
        Dim pair() As String, stat As Variant
        pair = Split(CStr(k), "|")
        stat = branchMonth(k)
        ws.Cells(r, 1).Value = pair(0)
        ws.Cells(r, 2).Value = pair(1)
        ws.Cells(r, 3).Value = stat(0)
        ws.Cells(r, 4).Value = stat(1)
        ws.Cells(r, 5).Value = Round(stat(1) * (1 + TAX_RATE), 0)
        r = r + 1
    Next k
    ws.Range("C2:E" & r).NumberFormat = "#,##0"
    ws.Columns.AutoFit
End Sub

Private Sub OutputInvoiceAndPdf(ByVal clientSum As Object, ByVal pdfDir As String)
    Dim wsList As Worksheet, wsTpl As Worksheet
    Set wsList = GetOrCreateSheet("取引先別帳票")
    Set wsTpl = GetOrCreateSheet("帳票PDFテンプレート")

    wsList.Cells.Clear
    wsList.Range("A1:F1").Value = Array("取引先名", "対象件数", "税抜金額（円）", "消費税10%（円）", "請求合計（円）", "PDFファイル名")
    wsList.Rows(1).Font.Bold = True

    Dim k As Variant, r As Long: r = 2
    For Each k In clientSum.Keys
        Dim stat As Variant, taxAmt As Long, totalAmt As Long, pdfName As String
        stat = clientSum(k)
        taxAmt = Round(stat(1) * TAX_RATE, 0)
        totalAmt = stat(1) + taxAmt
        pdfName = "請求書_" & Replace(Replace(CStr(k), "（架空）", ""), "/", "_") & ".pdf"

        wsList.Cells(r, 1).Value = CStr(k)
        wsList.Cells(r, 2).Value = stat(0)
        wsList.Cells(r, 3).Value = stat(1)
        wsList.Cells(r, 4).Value = taxAmt
        wsList.Cells(r, 5).Value = totalAmt
        wsList.Cells(r, 6).Value = pdfName

        ' テンプレートへ転記してPDF出力
        wsTpl.Range("B2").Value = CStr(k) & " 御中"
        wsTpl.Range("B4").Value = stat(0) & " 件"
        wsTpl.Range("B5").Value = stat(1)
        wsTpl.Range("B6").Value = taxAmt
        wsTpl.Range("B7").Value = totalAmt
        wsTpl.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfDir & "\" & pdfName, Quality:=xlQualityStandard

        r = r + 1
    Next k
    wsList.Range("B2:E" & r).NumberFormat = "#,##0"
    wsList.Columns.AutoFit
End Sub

Private Sub WriteCleanHeader(ByRef arr() As Variant)
    Dim h As Variant, c As Long
    h = Array("拠点ファイル", "伝票番号", "受注日", "取引先名", "商品区分", "数量", "単価", "小計", "状態", "要確認の理由")
    For c = 0 To UBound(h): arr(1, c + 1) = h(c): Next c
End Sub

Private Function AppendReason(ByVal cur As String, ByVal msg As String) As String
    If cur = "" Then AppendReason = msg Else AppendReason = cur & "／" & msg
End Function

Private Function NormalizeDateString(ByVal s As String) As String
    Dim t As String
    t = Replace(Replace(s, ".", "/"), "-", "/")
    If IsDate(t) Then NormalizeDateString = Format$(CDate(t), "yyyy-mm-dd") Else NormalizeDateString = ""
End Function

Private Function ParsePositiveLong(ByVal s As String) As Long
    Dim t As String
    t = Replace(Trim$(StrConv(s, vbNarrow)), ",", "")
    If IsNumeric(t) And InStr(t, ".") = 0 Then
        If CLng(t) > 0 Then ParsePositiveLong = CLng(t) Else ParsePositiveLong = 0
    Else
        ParsePositiveLong = 0
    End If
End Function

Private Function DetectBranch(ByVal fileName As String) As String
    If LCase$(Left$(fileName, 4)) = "east" Then
        DetectBranch = "東日本拠点"
    ElseIf LCase$(Left$(fileName, 4)) = "west" Then
        DetectBranch = "西日本拠点"
    Else
        DetectBranch = "その他拠点"
    End If
End Function

Private Sub AccumulateSummary(ByVal dict As Object, ByVal key As String, ByVal amount As Long)
    If dict.Exists(key) Then
        Dim cur As Variant
        cur = dict(key)
        dict(key) = Array(cur(0) + 1, cur(1) + amount)
    Else
        dict.Add key, Array(1, amount)
    End If
End Sub

Private Function GetOrCreateSheet(ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set GetOrCreateSheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If GetOrCreateSheet Is Nothing Then
        Set GetOrCreateSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        GetOrCreateSheet.Name = sheetName
    End If
End Function
