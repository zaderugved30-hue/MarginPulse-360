Attribute VB_Name = "MarginPulse"
Option Explicit
' Install in a copy of the command center saved as .xlsm in Windows Excel.
' No network access, sheet deletion or VBA project access is required.
Private Const ReportSheet As String = "Native_Views"
Private Const ControlSheet As String = "Native_Filters"

Private Function HasSheet(ByVal title As String) As Boolean
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.Name, title, vbTextCompare) = 0 Then HasSheet = True: Exit Function
    Next ws
End Function

Private Function FilterFields() As Variant
    FilterFields = Array("Year", "Region", "Category", "Segment", "Product Name", "Customer ID", "Order Status")
End Function

Public Sub BuildMarginPulse()
    Dim wb As Workbook, src As ListObject, views As Worksheet, panel As Worksheet
    Dim pc As PivotCache, pts(0 To 10) As PivotTable, pt As PivotTable, pf As PivotField
    Dim amount As PivotField, gp As PivotField, dataFld As PivotField
    Dim slice As SlicerCache, obj As Slicer, si As SlicerItem
    Dim axis As Variant, labels As Variant, fx As Variant, anchorRows As Variant
    Dim i As Long, j As Long, topRow As Long, stepName As String
    Dim prevCalc As XlCalculation, prevEvents As Boolean, prevScreen As Boolean
    Dim dollar As String, errMessage As String, started As Double
    Set wb = ThisWorkbook
    If HasSheet(ReportSheet) Or HasSheet(ControlSheet) Then
        MsgBox "Use the existing native views or run this once in a fresh copy. No sheets have been overwritten.", vbInformation
        Exit Sub
    End If
    prevCalc = Application.Calculation: prevEvents = Application.EnableEvents: prevScreen = Application.ScreenUpdating
    On Error GoTo Failed
    started = Timer
    stepName = "Validate the source table"
    Set src = wb.Worksheets("Cleaned_Data").ListObjects("tblCleanedData")
    If src.ListRows.Count = 0 Then Err.Raise 5, , "The clean table is empty."
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Set views = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    views.Name = ReportSheet
    Set panel = wb.Worksheets.Add(After:=views)
    panel.Name = ControlSheet
    views.Columns("A").ColumnWidth = 3
    views.Columns("B").ColumnWidth = 34
    views.Columns("C:I").ColumnWidth = 19
    panel.Columns("A").ColumnWidth = 3
    panel.Columns("B").ColumnWidth = 42
    panel.Columns("C:H").ColumnWidth = 17
    panel.Range("B2").Value = "MarginPulse 360    Native PivotTables"
    panel.Range("B2").Font.Bold = True
    panel.Range("B2").Font.Size = 16
    panel.Range("B3").Value = "Seven shared slicers. Use one item per slicer or clear it to copy filters to Dashboard."
    panel.Range("B4").Value = "Run SyncDashboard for the formula dashboard. Other statuses show values at placement."
    axis = Array("Year-Month", "Region", "Category", "Product Name", "Customer ID", "Discount Band", _
                 "Order Status", "Product Name", "Product Name", "Product Name", "Year")
    labels = Array("01   Monthly sales and profit", "02   Regions", "03   Categories", "04   Products", _
                   "05   Customers", "06   Discount and margin", "07   Order status", "08A   Top 10 by profit", _
                   "08B   Bottom 10 by profit", "09   Loss-making products", "10   Year-over-year growth")
    ' Customer detail is last so that its long list cannot collide with the other views.
    anchorRows = Array(5, 61, 87, 113, 555, 240, 270, 294, 326, 358, 495)
    fx = FilterFields()
    dollar = """$""#,##0.00;(""$""#,##0.00);""$""0.00"
    stepName = "Create one shared PivotCache"
    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=src.Name, Version:=xlPivotTableVersion15)
    pc.MissingItemsLimit = xlMissingItemsNone
    For i = 0 To 10
        stepName = labels(i)
        topRow = CLng(anchorRows(i))
        With views.Cells(topRow - 2, 2).Resize(1, 7)
            .Interior.Color = RGB(17, 45, 72)
            .Font.Color = vbWhite
            .Font.Bold = True
            .Cells(1, 1).Value = labels(i)
        End With
        Set pt = pc.CreatePivotTable(TableDestination:=views.Cells(topRow, 2), TableName:="mpView" & CStr(i + 1))
        Set pts(i) = pt
        pt.ManualUpdate = True
        pt.AllowMultipleFilters = True
        pt.PreserveFormatting = True
        pt.HasAutoFormat = False
        pt.TableStyle2 = "PivotStyleMedium9"
        pt.DisplayErrorString = True
        pt.ErrorString = ""
        With pt.PivotFields("KPI Eligible")
            .Orientation = xlPageField
            .Position = 1
            .CurrentPage = "1"
        End With
        Set pf = pt.PivotFields(CStr(axis(i)))
        pf.Orientation = xlRowField: pf.Position = 1
        Set amount = pt.AddDataField(pt.PivotFields("Sales Amount"), "Sales USD", xlSum)
        amount.NumberFormat = dollar
        Set gp = pt.AddDataField(pt.PivotFields("Profit Amount"), "Gross profit USD", xlSum)
        gp.NumberFormat = dollar
        If i = 0 Then
            Set dataFld = pt.CalculatedFields.Add(Name:="MP Margin", _
                Formula:="=IF('Sales Amount'=0,0,'Profit Amount'/'Sales Amount')", UseStandardFormula:=True)
        End If
        Set dataFld = pt.AddDataField(pt.PivotFields("MP Margin"), "Gross margin %", xlSum)
        dataFld.NumberFormat = "0.00%;(0.00%);0.00%"
        If i = 10 Then
            Set dataFld = pt.AddDataField(pt.PivotFields("Sales Amount"), "Sales YoY", xlSum)
            dataFld.Calculation = xlPercentDifferenceFrom
            dataFld.BaseField = "Year": dataFld.BaseItem = xlPrevious
            dataFld.NumberFormat = "0.00%;(0.00%);0.00%"
            Set dataFld = pt.AddDataField(pt.PivotFields("Profit Amount"), "Profit YoY", xlSum)
            dataFld.Calculation = xlPercentDifferenceFrom
            dataFld.BaseField = "Year": dataFld.BaseItem = xlPrevious
            dataFld.NumberFormat = "0.00%;(0.00%);0.00%"
        End If
        pt.RowAxisLayout xlTabularRow
        pt.ManualUpdate = False
        Select Case i
            Case 0, 5, 10
                pf.AutoSort xlAscending, pf.Name
            Case 7
                pf.PivotFilters.Add Type:=xlTopCount, DataField:=gp, Value1:=10
                pf.AutoSort xlDescending, gp.Name
            Case 8
                pf.PivotFilters.Add Type:=xlBottomCount, DataField:=gp, Value1:=10
                pf.AutoSort xlAscending, gp.Name
            Case 9
                pf.PivotFilters.Add Type:=xlValueIsLessThan, DataField:=gp, Value1:=0
                pf.AutoSort xlAscending, gp.Name
            Case Else
                pf.AutoSort xlDescending, amount.Name
        End Select
        panel.Hyperlinks.Add Anchor:=panel.Cells(29 + i, 2), Address:="", _
            SubAddress:="'" & ReportSheet & "'!B" & (topRow - 2), TextToDisplay:=CStr(labels(i))
        views.Hyperlinks.Add Anchor:=views.Cells(topRow - 2, 8), Address:="", _
            SubAddress:="'" & ControlSheet & "'!B2", TextToDisplay:="Filters"
        views.Cells(topRow - 2, 8).Font.Color = vbWhite
    Next i
    For i = 0 To 6
        stepName = "Connect slicer " & CStr(fx(i))
        Set slice = wb.SlicerCaches.Add(pts(0), CStr(fx(i)), "scPulse" & CStr(i))
        For j = 1 To 10
            slice.PivotTables.AddPivotTable pts(j)
        Next j
        Set obj = slice.Slicers.Add(SlicerDestination:=panel, Name:="slPulse" & CStr(i), _
            Caption:=CStr(fx(i)), Top:=76 + (i \ 4) * 162, Left:=18 + (i Mod 4) * 182, Width:=176, Height:=155)
        If slice.PivotTables.Count <> 11 Then Err.Raise 5, , "A slicer did not connect to every report."
        If i = 6 Then
            slice.ClearManualFilter
            For Each si In slice.SlicerItems
                If si.Caption <> "Completed" Then si.Selected = False
            Next si
        End If
    Next i
    panel.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.Zoom = 85
    GoTo Finished
Failed:
    errMessage = stepName & " (" & Err.Number & ") " & Err.Description
Finished:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Application.Calculation = prevCalc
    If Len(errMessage) > 0 Then
        MsgBox errMessage & vbCrLf & "Close this copy without saving and retry in a fresh macro-enabled copy.", vbExclamation
    Else
        MsgBox "Built 10 reports (11 PivotTables) with seven connected slicers in " & _
            Format((Timer - started + 86400) Mod 86400, "0") & " seconds.", vbInformation
    End If
End Sub

Public Sub SyncDashboard()
    Dim chosen(0 To 6) As Variant, addr As Variant, sc As SlicerCache, item As SlicerItem
    Dim i As Long, n As Long, ws As Worksheet, prevCalc As XlCalculation
    If Not HasSheet(ControlSheet) Then MsgBox "Run BuildMarginPulse first.": Exit Sub
    Set ws = ThisWorkbook.Worksheets("Dashboard")
    addr = Array("B6", "E6", "H6", "L6", "P6", "U6", "W6")
    prevCalc = Application.Calculation
    On Error GoTo Failed
    For i = 0 To 6
        Set sc = ThisWorkbook.SlicerCaches("scPulse" & CStr(i))
        chosen(i) = "All"
        If Not sc.FilterCleared Then
            n = 0
            For Each item In sc.SlicerItems
                If item.Selected Then
                    n = n + 1: chosen(i) = item.Caption
                    If n > 1 Then Exit For
                End If
            Next item
            If n <> 1 Or chosen(i) = "(blank)" Then
                MsgBox "Choose one nonblank value or clear the " & sc.SourceName & " slicer. The dashboard has not changed."
                Exit Sub
            End If
        End If
    Next i
    If chosen(0) <> "All" Then chosen(0) = CLng(chosen(0))
    Application.Calculation = xlCalculationManual
    For i = 0 To 6
        ws.Range(addr(i)).Value2 = chosen(i)
    Next i
    Application.Calculate
    Application.Calculation = prevCalc
    ws.Activate
    Exit Sub
Failed:
    Application.Calculation = prevCalc
    MsgBox Err.Description, vbExclamation
End Sub

' Optional. Reads an already refreshed staging table. Preserves the live formulas.
Public Sub ApplyVerifiedStaging()
    Dim st As ListObject, dst As ListObject
    Dim earlier As XlCalculation, running As Boolean, i As Long, j As Long
    Dim D As Variant, seen As Object, key As String, problem As String
    Dim outN As Long, badN As Long, gross As Currency, sales As Currency
    Dim blocks As Variant, b As Variant, oldData(0 To 3) As Variant, startCol As Long, w As Long
    earlier = Application.Calculation
    On Error GoTo Failed
    Set st = ThisWorkbook.Worksheets("PQ_Staging").ListObjects("mpStage")
    Set dst = ThisWorkbook.Worksheets("Cleaned_Data").ListObjects("tblCleanedData")
    If st.ListRows.Count <> 49920 Or st.ListColumns.Count <> 38 Then Err.Raise 5, , "Wrong staging size."
    If dst.ListRows.Count <> 49920 Or dst.ListColumns.Count <> 41 Then Err.Raise 5, , "Unexpected destination size."
    For j = 1 To 38
        If st.ListColumns(j).Name <> dst.ListColumns(j).Name Then Err.Raise 5, , "Column mismatch at " & CStr(j)
    Next j
    Set seen = CreateObject("Scripting.Dictionary")
    D = st.DataBodyRange.Value2
    For i = 1 To UBound(D, 1)
        key = CStr(D(i, 21))
        If Len(key) = 0 Or key <> CStr(D(i, 1)) & "-" & CStr(D(i, 2)) Then Err.Raise 5, , "Invalid transaction key."
        If seen.Exists(key) Then Err.Raise 5, , "Duplicate key " & key
        seen.Add key, True
        If D(i, 30) = "Outlier - Review" Then outN = outN + 1
        If D(i, 32) = 0 Then badN = badN + 1
        If D(i, 32) = 1 And D(i, 20) = "Completed" Then
            gross = gross + CCur(D(i, 19))
            sales = sales + CCur(D(i, 17))
        End If
    Next i
    If badN <> 165 Or outN <> 870 Or sales <> CCur(9027531.78) Or gross <> CCur(1881281.1) Then
        Err.Raise 5, , "This query does not reconcile to the approved synthetic source. Check its output before publishing."
    End If
    ' A:P, T, V:AA, AC:AL only. Q:S, U, AB and AM:AO remain formula columns.
    blocks = Array(Array(1, 16), Array(20, 1), Array(22, 6), Array(29, 10))
    For i = 0 To 3
        b = blocks(i)
        oldData(i) = dst.DataBodyRange.Cells(1, b(0)).Resize(49920, b(1)).Value2
    Next i
    Application.Calculation = xlCalculationManual
    running = True
    For i = 0 To 3
        b = blocks(i): startCol = b(0): w = b(1)
        dst.DataBodyRange.Cells(1, startCol).Resize(49920, w).Value2 = st.DataBodyRange.Cells(1, startCol).Resize(49920, w).Value2
    Next i
    Application.CalculateFull
    If Application.WorksheetFunction.CountIf(ThisWorkbook.Worksheets("QC_Checklist").Range("E6:E25"), "Pass") <> 20 Then
        Err.Raise 5, , "Live controls did not reconcile."
    End If
    running = False
    Application.Calculation = earlier
    MsgBox "The approved data matches all baseline controls. Refresh the native PivotCache if installed.", vbInformation
    Exit Sub
Failed:
    problem = Err.Description
    If running Then
        On Error Resume Next
        For i = 0 To 3
            b = blocks(i)
            dst.DataBodyRange.Cells(1, b(0)).Resize(49920, b(1)).Value2 = oldData(i)
        Next i
        Application.CalculateFull
    End If
    Application.Calculation = earlier
    MsgBox problem & vbCrLf & "Refresh stopped. Keep the original .xlsx and do not save this copy until checked.", vbExclamation
End Sub
