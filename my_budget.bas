Attribute VB_Name = "Module1"
Option Explicit

Sub 明細集計作成()

    ' 新しいシートを挿入
    Dim currentYear As Integer
    currentYear = Year(Date)
    Sheets.Add(After:=Sheets(Sheets.Count)).Name = CStr(currentYear)
    
    ' 項目を記入
    With Sheets(CStr(currentYear))
        .Cells(1, 1).Value = "利用日"
        .Cells(1, 2).Value = "利用店名"
        .Cells(1, 3).Value = "利用金額"
        .Cells(1, 4).Value = "区分"
    End With

    ' データ転記
    Dim sourceSheet As Worksheet
    Dim targetSheet As Worksheet
    Dim lastRow As Long
    Dim targetRow As Long
    
    Set targetSheet = Sheets(CStr(currentYear))
    
    ' 最後のシートまで繰り返す
    For Each sourceSheet In Worksheets
        If sourceSheet.Name <> targetSheet.Name Then
            ' 転記元の最終行を取得
            lastRow = sourceSheet.Cells(sourceSheet.Rows.Count, 1).End(xlUp).Row
            
            ' 転記先の最終行を取得
            targetRow = targetSheet.Cells(targetSheet.Rows.Count, 1).End(xlUp).Row + 1
            
            ' データ転記
            sourceSheet.Range(sourceSheet.Cells(2, 1), sourceSheet.Cells(lastRow, 4)).Copy _
                targetSheet.Range(targetSheet.Cells(targetRow, 1), targetSheet.Cells(targetRow + lastRow - 2, 4))
        End If
    Next sourceSheet

    MsgBox "明細の集計が完了しました。", vbInformation

End Sub

Sub 家計簿集計()

 ' 新しいシートを挿入
    Dim currentYear As Integer
    currentYear = Year(Date)
    Sheets.Add(After:=Sheets(Sheets.Count)).Name = CStr(currentYear)
    
    ' 項目を記入
    With Sheets(CStr(currentYear))
        .Cells(1, 1).Value = "日付"
        .Cells(1, 2).Value = "項目"
        .Cells(1, 3).Value = "店舗"
        .Cells(1, 4).Value = "金額"
    End With

    ' データ転記
    Dim sourceSheet As Worksheet
    Dim targetSheet As Worksheet
    Dim lastRow As Long
    Dim targetRow As Long
    
    Set targetSheet = Sheets(CStr(currentYear))
    
    ' 最後のシートまで繰り返す
    For Each sourceSheet In Worksheets
        If sourceSheet.Name <> targetSheet.Name Then
            ' 転記元の最終行を取得
            lastRow = sourceSheet.Cells(sourceSheet.Rows.Count, 1).End(xlUp).Row
            
            ' 転記先の最終行を取得
            targetRow = targetSheet.Cells(targetSheet.Rows.Count, 1).End(xlUp).Row + 1
            
            ' データ転記
            sourceSheet.Range(sourceSheet.Cells(2, 1), sourceSheet.Cells(lastRow, 4)).Copy _
                targetSheet.Range(targetSheet.Cells(targetRow, 1), targetSheet.Cells(targetRow + lastRow - 2, 4))
        End If
    Next sourceSheet

    MsgBox "家計簿の集計が完了しました。", vbInformation

End Sub
