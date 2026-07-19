Attribute VB_Name = "modMonthlyReport"
' =====================================================================
' MonthlyReport.bas  -  builds the monthly sales summary
' Last touched: J.K. 2014-06-11  ("do not change the colors, Sandra
' wants them like this")
' Assumes raw dump is pasted on sheet "RawData" with headers in row 1:
'   A=OrderID  B=Date  C=Region  D=Product  E=Qty  F=UnitPrice
' =====================================================================
Option Explicit

Const RAW_SHEET As String = "RawData"
Const RPT_SHEET As String = "Report"

Sub BuildMonthlyReport()
    Dim wsRaw As Worksheet, wsRpt As Worksheet
    Dim lastRow As Long, r As Long
    Dim dictRev As Object, dictQty As Object
    Dim sMonth As String, vKey As Variant
    Dim dblPrice As Double, lngQty As Long
    Dim outRow As Long

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False

    Set wsRaw = ThisWorkbook.Sheets(RAW_SHEET)
    Set dictRev = CreateObject("Scripting.Dictionary")
    Set dictQty = CreateObject("Scripting.Dictionary")

    ' wipe and recreate the report sheet every run
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets(RPT_SHEET).Delete
    Application.DisplayAlerts = True
    On Error GoTo ErrHandler
    Set wsRpt = ThisWorkbook.Sheets.Add(After:=wsRaw)
    wsRpt.Name = RPT_SHEET

    lastRow = wsRaw.Cells(wsRaw.Rows.Count, "A").End(xlUp).Row

    For r = 2 To lastRow
        ' skip junk rows the accounting export leaves behind
        If Not IsDate(wsRaw.Cells(r, 2).Value) Then GoTo NextRow
        If Trim(wsRaw.Cells(r, 4).Value) = "" Then GoTo NextRow

        lngQty = Val(wsRaw.Cells(r, 5).Value)
        If lngQty <= 0 Then GoTo NextRow

        ' price sometimes comes over as "$1,234.56" text
        dblPrice = Val(Replace(Replace(CStr(wsRaw.Cells(r, 6).Value), "$", ""), ",", ""))
        If dblPrice <= 0 Then GoTo NextRow

        sMonth = Format(CDate(wsRaw.Cells(r, 2).Value), "yyyy-mm")
        If Not dictRev.Exists(sMonth) Then
            dictRev.Add sMonth, 0#
            dictQty.Add sMonth, 0
        End If
        dictRev(sMonth) = dictRev(sMonth) + (dblPrice * lngQty)
        dictQty(sMonth) = dictQty(sMonth) + lngQty
NextRow:
    Next r

    ' ---- write the summary block ----
    wsRpt.Activate
    Range("A1").Value = "Monthly Sales Summary"
    Range("A1").Font.Bold = True
    Range("A1").Font.Size = 14
    Range("A3").Value = "Month"
    Range("B3").Value = "Units"
    Range("C3").Value = "Revenue"
    Range("A3:C3").Font.Bold = True
    Range("A3:C3").Interior.Color = RGB(31, 78, 121)
    Range("A3:C3").Font.Color = vbWhite

    outRow = 4
    For Each vKey In dictRev.Keys
        wsRpt.Cells(outRow, 1).Value = vKey
        wsRpt.Cells(outRow, 2).Value = dictQty(vKey)
        wsRpt.Cells(outRow, 3).Value = dictRev(vKey)
        outRow = outRow + 1
    Next vKey

    wsRpt.Range("C4:C" & outRow - 1).NumberFormat = "$#,##0.00"
    wsRpt.Columns("A:C").AutoFit

    ' grand total with the double border Sandra likes
    wsRpt.Cells(outRow, 1).Value = "TOTAL"
    wsRpt.Cells(outRow, 1).Font.Bold = True
    wsRpt.Cells(outRow, 3).Formula = "=SUM(C4:C" & outRow - 1 & ")"
    wsRpt.Cells(outRow, 3).NumberFormat = "$#,##0.00"
    wsRpt.Range("A" & outRow & ":C" & outRow).Borders(xlEdgeTop).LineStyle = xlDouble

    Application.ScreenUpdating = True
    MsgBox "Report built: " & outRow - 4 & " months.", vbInformation
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "BuildMonthlyReport failed: " & Err.Description, vbCritical
End Sub
