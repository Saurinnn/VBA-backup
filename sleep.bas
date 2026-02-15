Attribute VB_Name = "Module1"
Option Explicit

Sub AddDateAndPrint()

    Dim i As Integer

    For i = 1 To 3
        ' 手順1：B5の値に+30して日付表示に直す
        With Range("B5")
            .Value = .Value + 31
            .NumberFormat = "mm/dd"
        End With

        ' 手順2：印刷する
        ActiveSheet.PrintOut
    Next i

End Sub

