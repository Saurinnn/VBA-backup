Attribute VB_Name = "Module1"
Option Explicit

Sub sample()
Dim Driver As New Selenium.WebDriver
Dim i As Long, j As Long
Dim lstR As Long
Dim txt1 As String, txt2 As String, txt3 As String, txt4 As String
Dim sel3 As String, sel4 As String
Dim durl As String

lstR = Cells(Rows.Count, 1).End(xlUp).Row + 1

Range("A1").CurrentRegion.Offset(1).ClearContents

For j = 1 To 3
   
   
 If j >= 2 Then
   
    For i = 1 To 10
      Driver.Start "chrome", "https://ownedmedia-library.com/page/" & j & "/"
      Driver.Get "/"
      Driver.FindElementByCss("#list > div:nth-child(" & i & ") > div > a:nth-child(4) > div > div").Click
      txt1 = Driver.FindElementByCss("#companyInfo > div > h3").Text
      Cells(lstR, 1) = txt1
      txt2 = Driver.FindElementByCss("#companyInfo > div > div > div.text-box > p > a").Text
      Cells(lstR, 2) = txt2
  
  
      txt3 = Driver.FindElementByClass("company-data").FindElementByCss("div > table > tbody > tr:nth-child(1) > td").Text
      Cells(lstR, 3) = txt3
      txt4 = Driver.FindElementByClass("company-data").FindElementByCss("div > table > tbody > tr:nth-child(2) > td").Text
      Cells(lstR, 4) = txt4
      
      lstR = lstR + 1
      Driver.Close
  Next i
  Else
  For i = 1 To 10
      Driver.Start "chrome", "https://ownedmedia-library.com/"
      Driver.Get "/"
      Driver.FindElementByCss("#list > div:nth-child(" & i & ") > div > a:nth-child(4) > div > div").Click
      txt1 = Driver.FindElementByCss("#companyInfo > div > h3").Text
      Cells(lstR, 1) = txt1
      txt2 = Driver.FindElementByCss("#companyInfo > div > div > div.text-box > p > a").Text
      Cells(lstR, 2) = txt2
  
  
      txt3 = Driver.FindElementByClass("company-data").FindElementByCss("div > table > tbody > tr:nth-child(1) > td").Text
      Cells(lstR, 3) = txt3
      txt4 = Driver.FindElementByClass("company-data").FindElementByCss("div > table > tbody > tr:nth-child(2) > td").Text
      Cells(lstR, 4) = txt4
      
      lstR = lstR + 1
      Driver.Close
  Next i
  End If
Next j

Set Driver = Nothing
End Sub

Sub IDtaker()
Dim Driver As New Selenium.WebDriver
Dim pid As String, pid2 As String

Driver.Start "chrome", "https://ownedmedia-library.com/00008-adobe-blog/"
  Driver.Get "/"
  pid = Driver.FindElementByClass("company-data").FindElementByCss("div > table > tbody > tr:nth-child(2) > td").Text
  pid2 = Driver.FindElementByCss("div.company-data > div > table > tbody > tr:nth-child(1) > td").Text
  Debug.Print pid
  Debug.Print pid2
End Sub

Sub durl()
Dim Driver As New Selenium.WebDriver
Dim i As Long, j As Long
Dim lstR As Long
Dim txt1 As String, txt2 As String, txt3 As String, txt4 As String
Dim sel3 As String, sel4 As String
Dim durl As String

j = 2
  Driver.Start "chrome", "https://ownedmedia-library.com/page/" & j & "/"
      Driver.Get "/"
      Stop

End Sub
