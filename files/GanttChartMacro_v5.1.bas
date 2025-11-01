Attribute VB_Name = "GanttChartMacro"
Option Explicit

' ===================================================
' GANTT CHART GENERATOR MACRO - FIXED VERSION
' ===================================================

Sub GenerateGanttChart()
    
    On Error GoTo ErrorHandler
    
    Dim wsParams As Worksheet
    Dim wsTemplate As Worksheet
    Dim wsGantt As Worksheet
    Dim startDate As Date
    Dim endDate As Date
    Dim scaleType As String
    Dim taskColor As String
    Dim subtaskColor As String
    Dim weekendColor As String
    Dim excludeWeekends As Boolean
    Dim holidays() As Date
    Dim holidayCount As Integer
    Dim sheetName As String
    Dim i As Long
    Dim lastRow As Long
    Dim rawScale As String
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Set wsParams = ThisWorkbook.Worksheets("Parameters")
    Set wsTemplate = ThisWorkbook.Worksheets("Task Template")
    
    ' Read basic parameters
    startDate = wsParams.Range("B4").Value
    endDate = wsParams.Range("B5").Value
    
    ' Read and clean scale value
    rawScale = CStr(wsParams.Range("B8").Value)  ' FIXED: Changed from B7 to B8
    rawScale = Replace(rawScale, vbCrLf, "")
    rawScale = Replace(rawScale, vbCr, "")
    rawScale = Replace(rawScale, vbLf, "")
    rawScale = Replace(rawScale, vbTab, "")
    rawScale = Trim(rawScale)
    scaleType = UCase(rawScale)
    
    ' Validate scale type
    Select Case scaleType
        Case "HOUR", "DAY", "WEEK", "MONTH", "QUARTER", "YEAR"
            ' Valid scale type
        Case Else
            MsgBox "Invalid scale type: [" & scaleType & "]" & vbLf & _
                   "Valid options: Hour, Day, Week, Month, Quarter, Year" & vbLf & _
                   "Using DAY as default.", vbExclamation
            scaleType = "DAY"
    End Select
    
    taskColor = wsParams.Range("B11").Value
    subtaskColor = wsParams.Range("B12").Value
    weekendColor = wsParams.Range("B13").Value
    excludeWeekends = (UCase(Trim(wsParams.Range("B16").Value)) = "YES")  ' FIXED: Changed from B13 to B16
    
    ' Validate parameters
    If Not IsDate(startDate) Or Not IsDate(endDate) Then
        MsgBox "Error: Start Date or End Date is invalid!", vbCritical
        GoTo CleanUp
    End If
    
    If endDate < startDate Then
        MsgBox "Error: End Date must be greater than Start Date!", vbCritical
        GoTo CleanUp
    End If
    
    ' Load holidays
    holidayCount = 0
    i = 19  ' FIXED: Changed from 16 to 19 (first holiday row)
    Do While wsParams.Cells(i, 1).Value <> ""
        If IsDate(wsParams.Cells(i, 1).Value) Then
            holidayCount = holidayCount + 1
            ReDim Preserve holidays(1 To holidayCount)
            holidays(holidayCount) = CDate(wsParams.Cells(i, 1).Value)
        End If
        i = i + 1
    Loop
    
    ' Create new sheet
    sheetName = Format(Now, "YYYYMMDD_HHmmss")
    Set wsGantt = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    wsGantt.Name = sheetName
    
    ' Store parameters for auto-recalc
    Call StoreSheetParameters(wsGantt, startDate, scaleType, taskColor, subtaskColor, _
                              excludeWeekends, holidays, holidayCount)
    
    ' Generate Gantt chart
    Call CreateGanttStructure(wsGantt, wsTemplate, startDate, endDate, scaleType, _
                             taskColor, subtaskColor, weekendColor, excludeWeekends, holidays, holidayCount)
    
    ' Show setup instructions
    Dim msg As String
    msg = "✅ Gantt Chart created: " & sheetName & vbLf & vbLf & _
          "⚡ TO ENABLE AUTO-RECALC:" & vbLf & vbLf & _
          "1. Alt+F11 (VBA Editor)" & vbLf & _
          "2. Find sheet '" & sheetName & "' in left panel" & vbLf & _
          "3. Double-click it" & vbLf & _
          "4. Paste:" & vbLf & vbLf & _
          "Private Sub Worksheet_Change(ByVal Target As Range)" & vbLf & _
          "    Call GanttWorksheetEvents.OnGanttCellChange(Me, Target)" & vbLf & _
          "End Sub"
    
    MsgBox msg, vbInformation

    
CleanUp:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Exit Sub
    
ErrorHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Error occurred: " & Err.Description & vbLf & _
           "Error number: " & Err.Number, vbCritical
    
End Sub

Sub CreateGanttStructure(wsGantt As Worksheet, wsTemplate As Worksheet, _
                        startDate As Date, endDate As Date, scaleType As String, _
                        taskColor As String, subtaskColor As String, weekendColor As String, _
                        excludeWeekends As Boolean, holidays() As Date, holidayCount As Integer)
    
    Dim row As Long
    Dim col As Long
    Dim lastRow As Long
    Dim i As Long
    Dim currentDate As Date
    Dim colCount As Long
    Dim taskStartCol As Long
    Dim dateRow As Long
    Dim periodRow As Long
    Dim headerRow As Long
    Dim taskStartRow As Long
    
    taskStartCol = 7
    dateRow = 1
    periodRow = 2
    headerRow = 3
    taskStartRow = 4
    
    With wsGantt
        .Cells(headerRow, 1).Value = "ID"
        .Cells(headerRow, 2).Value = "Task Name"
        .Cells(headerRow, 3).Value = "Duration"
        .Cells(headerRow, 4).Value = "Start"
        .Cells(headerRow, 5).Value = "End"
        .Cells(headerRow, 6).Value = "Notes"
        
        With .Range(.Cells(headerRow, 1), .Cells(headerRow, 6))
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(54, 96, 146)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Borders.Weight = xlThin
        End With
        
        .Columns(1).ColumnWidth = 5
        .Columns(2).ColumnWidth = 35
        .Columns(3).ColumnWidth = 12
        .Columns(4).ColumnWidth = 12
        .Columns(5).ColumnWidth = 12
        .Columns(6).ColumnWidth = 15
    End With
    
    lastRow = wsTemplate.Cells(wsTemplate.Rows.Count, 2).End(xlUp).row
    If lastRow > 1 Then
        wsTemplate.Range("A2:F" & lastRow).Copy
        wsGantt.Range("A" & taskStartRow).PasteSpecial xlPasteAll
        Application.CutCopyMode = False
    End If
    
    colCount = CalculateColumnCount(startDate, endDate, scaleType)
    
    col = taskStartCol
    Select Case scaleType
        Case "HOUR"
            Call CreateHourlyScale(wsGantt, startDate, endDate, col, dateRow, periodRow, headerRow)
        Case "DAY"
            Call CreateDailyScale(wsGantt, startDate, endDate, col, dateRow, periodRow, headerRow, _
                                 excludeWeekends, holidays, holidayCount, weekendColor)
        Case "WEEK"
            Call CreateWeeklyScale(wsGantt, startDate, endDate, col, dateRow, periodRow, headerRow)
        Case "MONTH"
            Call CreateMonthlyScale(wsGantt, startDate, endDate, col, dateRow, periodRow, headerRow)
        Case "QUARTER"
            Call CreateQuarterlyScale(wsGantt, startDate, endDate, col, dateRow, periodRow, headerRow)
        Case "YEAR"
            Call CreateYearlyScale(wsGantt, startDate, endDate, col, dateRow, periodRow, headerRow)
    End Select
    
    Call DrawGanttBars(wsGantt, taskStartRow, taskStartCol, startDate, scaleType, _
                      taskColor, subtaskColor, excludeWeekends, holidays, holidayCount)
    
    wsGantt.Activate
    wsGantt.Range("G4").Select
    ActiveWindow.FreezePanes = True
    
End Sub

Function CalculateColumnCount(startDate As Date, endDate As Date, scaleType As String) As Long
    Dim days As Long
    days = endDate - startDate + 1
    
    Select Case scaleType
        Case "HOUR"
            CalculateColumnCount = days * 24
        Case "DAY"
            CalculateColumnCount = days
        Case "WEEK"
            CalculateColumnCount = Application.WorksheetFunction.RoundUp(days / 7, 0)
        Case "MONTH"
            CalculateColumnCount = DateDiff("m", startDate, endDate) + 1
        Case "QUARTER"
            CalculateColumnCount = Application.WorksheetFunction.RoundUp(DateDiff("m", startDate, endDate) / 3, 0) + 1
        Case "YEAR"
            CalculateColumnCount = DateDiff("yyyy", startDate, endDate) + 1
        Case Else
            CalculateColumnCount = days
    End Select
End Function

Sub CreateDailyScale(ws As Worksheet, startDate As Date, endDate As Date, _
                    startCol As Long, dateRow As Long, periodRow As Long, headerRow As Long, _
                    excludeWeekends As Boolean, holidays() As Date, holidayCount As Integer, _
                    weekendColor As String)
    
    Dim currentDate As Date
    Dim col As Long
    Dim weekNum As Long
    Dim currentWeek As Long
    Dim weekStartCol As Long
    Dim dayName As String
    Dim isWeekend As Boolean
    Dim isHoliday As Boolean
    Dim i As Integer
    
    col = startCol
    currentDate = startDate
    currentWeek = -1
    
    Do While currentDate <= endDate
        weekNum = Application.WorksheetFunction.IsoWeekNum(currentDate)
        
        If weekNum <> currentWeek Then
            If currentWeek <> -1 Then
                If col - 1 > weekStartCol Then
                    ws.Range(ws.Cells(periodRow, weekStartCol), ws.Cells(periodRow, col - 1)).Merge
                End If
            End If
            currentWeek = weekNum
            weekStartCol = col
            ws.Cells(periodRow, col).Value = "Week " & weekNum
        End If
        
        ws.Cells(headerRow, col).Value = Format(currentDate, "DD MMM")
        dayName = Format(currentDate, "DDD")
        ws.Cells(headerRow, col).Value = ws.Cells(headerRow, col).Value & vbLf & dayName
        
        isWeekend = (Weekday(currentDate, vbMonday) >= 6)
        
        isHoliday = False
        If holidayCount > 0 Then
            For i = 1 To holidayCount
                If holidays(i) = currentDate Then
                    isHoliday = True
                    Exit For
                End If
            Next i
        End If
        
        With ws.Cells(headerRow, col)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Size = 8
            .WrapText = True
            .ColumnWidth = 3
            .Borders.Weight = xlThin
            
            If isWeekend Or isHoliday Then
                .Interior.Color = RGB(CLng("&H" & Right(weekendColor, 2)), _
                                     CLng("&H" & Mid(weekendColor, 3, 2)), _
                                     CLng("&H" & Left(weekendColor, 2)))
            Else
                .Interior.Color = RGB(255, 255, 255)
            End If
        End With
        
        With ws.Cells(periodRow, weekStartCol)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Bold = True
            .Font.Size = 9
            .Interior.Color = RGB(217, 217, 217)
            .Borders.Weight = xlThin
        End With
        
        col = col + 1
        currentDate = currentDate + 1
    Loop
    
    If col - 1 > weekStartCol Then
        ws.Range(ws.Cells(periodRow, weekStartCol), ws.Cells(periodRow, col - 1)).Merge
    End If
    
End Sub

Sub CreateHourlyScale(ws As Worksheet, startDate As Date, endDate As Date, _
                     startCol As Long, dateRow As Long, periodRow As Long, headerRow As Long)
    
    Dim currentDate As Date
    Dim currentHour As Integer
    Dim col As Long
    Dim dayStartCol As Long
    Dim currentDay As Date
    
    col = startCol
    currentDate = startDate
    currentDay = Int(startDate)
    dayStartCol = col
    
    ' Adjust end date to include full day (add 23 hours and 59 minutes if no time specified)
    Dim adjustedEndDate As Date
    If endDate = Int(endDate) Then
        ' End date has no time component, add full day
        adjustedEndDate = endDate + 1 - 1 / 24  ' Add 23 hours (to include last hour of the day)
    Else
        adjustedEndDate = endDate
    End If
    
    ' Set first day header immediately
    ws.Cells(periodRow, col).Value = Format(currentDay, "DD MMM YYYY")
    
    Do While currentDate <= adjustedEndDate
        ' Check if day changed
        If Int(currentDate) <> currentDay Then
            ' Merge previous day's columns
            If col > dayStartCol Then
                ws.Range(ws.Cells(periodRow, dayStartCol), ws.Cells(periodRow, col - 1)).Merge
            End If
            ' Start new day
            currentDay = Int(currentDate)
            dayStartCol = col
            ws.Cells(periodRow, col).Value = Format(currentDay, "DD MMM YYYY")
        End If
        
        ' Hour label
        currentHour = Hour(currentDate)
        ws.Cells(headerRow, col).Value = Format(currentHour, "00") & ":00"
        
        ' Format hour cell
        With ws.Cells(headerRow, col)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Size = 8
            .ColumnWidth = 4  ' FIXED: Increased from 2.5 to 4 for better visibility
            .Borders.Weight = xlThin
        End With
        
        ' Format day header (parent unit)
        With ws.Cells(periodRow, dayStartCol)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Bold = True
            .Font.Size = 9
            .Interior.Color = RGB(217, 217, 217)
            .Borders.Weight = xlThin
        End With
        
        col = col + 1
        currentDate = currentDate + 1 / 24
    Loop
    
    ' Merge last day's columns
    If col > dayStartCol Then
        ws.Range(ws.Cells(periodRow, dayStartCol), ws.Cells(periodRow, col - 1)).Merge
    End If
    
End Sub

Sub CreateWeeklyScale(ws As Worksheet, startDate As Date, endDate As Date, _
                     startCol As Long, dateRow As Long, periodRow As Long, headerRow As Long)
    
    Dim currentDate As Date
    Dim col As Long
    Dim weekNum As Long
    Dim monthStartCol As Long
    Dim currentMonth As String
    Dim monthName As String
    
    col = startCol
    currentDate = startDate
    currentMonth = ""
    monthStartCol = col
    
    Do While Weekday(currentDate, vbMonday) <> 1
        currentDate = currentDate - 1
    Loop
    
    Do While currentDate <= endDate
        weekNum = Application.WorksheetFunction.IsoWeekNum(currentDate)
        monthName = Format(currentDate, "MMMM YYYY")
        
        If monthName <> currentMonth Then
            If currentMonth <> "" Then
                If col > monthStartCol Then
                    ws.Range(ws.Cells(periodRow, monthStartCol), ws.Cells(periodRow, col - 1)).Merge
                End If
            End If
            currentMonth = monthName
            monthStartCol = col
            ws.Cells(periodRow, col).Value = monthName
        End If
        
        ws.Cells(headerRow, col).Value = "W" & weekNum
        
        With ws.Cells(headerRow, col)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Size = 9
            .ColumnWidth = 4
            .Borders.Weight = xlThin
        End With
        
        With ws.Cells(periodRow, monthStartCol)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Bold = True
            .Font.Size = 9
            .Interior.Color = RGB(217, 217, 217)
            .Borders.Weight = xlThin
        End With
        
        col = col + 1
        currentDate = currentDate + 7
    Loop
    
    If col > monthStartCol Then
        ws.Range(ws.Cells(periodRow, monthStartCol), ws.Cells(periodRow, col - 1)).Merge
    End If
    
End Sub

Sub CreateMonthlyScale(ws As Worksheet, startDate As Date, endDate As Date, _
                      startCol As Long, dateRow As Long, periodRow As Long, headerRow As Long)
    
    Dim currentDate As Date
    Dim col As Long
    Dim yearStartCol As Long
    Dim currentYear As Integer
    Dim yearNum As Integer
    
    col = startCol
    currentDate = DateSerial(Year(startDate), Month(startDate), 1)
    currentYear = 0
    yearStartCol = col
    
    Do While currentDate <= endDate
        yearNum = Year(currentDate)
        
        If yearNum <> currentYear Then
            If currentYear <> 0 Then
                If col > yearStartCol Then
                    ws.Range(ws.Cells(periodRow, yearStartCol), ws.Cells(periodRow, col - 1)).Merge
                End If
            End If
            currentYear = yearNum
            yearStartCol = col
            ws.Cells(periodRow, col).Value = yearNum
        End If
        
        ws.Cells(headerRow, col).Value = Format(currentDate, "MMM")
        
        With ws.Cells(headerRow, col)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Size = 9
            .ColumnWidth = 5
            .Borders.Weight = xlThin
        End With
        
        With ws.Cells(periodRow, yearStartCol)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Bold = True
            .Font.Size = 10
            .Interior.Color = RGB(217, 217, 217)
            .Borders.Weight = xlThin
        End With
        
        col = col + 1
        currentDate = DateAdd("m", 1, currentDate)
    Loop
    
    If col > yearStartCol Then
        ws.Range(ws.Cells(periodRow, yearStartCol), ws.Cells(periodRow, col - 1)).Merge
    End If
    
End Sub

Sub CreateQuarterlyScale(ws As Worksheet, startDate As Date, endDate As Date, _
                        startCol As Long, dateRow As Long, periodRow As Long, headerRow As Long)
    
    Dim currentDate As Date
    Dim col As Long
    Dim quarterNum As Integer
    Dim yearStartCol As Long
    Dim currentYear As Integer
    Dim yearNum As Integer
    
    col = startCol
    currentDate = DateSerial(Year(startDate), Int((Month(startDate) - 1) / 3) * 3 + 1, 1)
    currentYear = 0
    yearStartCol = col
    
    Do While currentDate <= endDate
        quarterNum = Int((Month(currentDate) - 1) / 3) + 1
        yearNum = Year(currentDate)
        
        If yearNum <> currentYear Then
            If currentYear <> 0 Then
                If col > yearStartCol Then
                    ws.Range(ws.Cells(periodRow, yearStartCol), ws.Cells(periodRow, col - 1)).Merge
                End If
            End If
            currentYear = yearNum
            yearStartCol = col
            ws.Cells(periodRow, col).Value = yearNum
        End If
        
        ws.Cells(headerRow, col).Value = "Q" & quarterNum
        
        With ws.Cells(headerRow, col)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Size = 9
            .ColumnWidth = 6
            .Borders.Weight = xlThin
        End With
        
        With ws.Cells(periodRow, yearStartCol)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Bold = True
            .Font.Size = 10
            .Interior.Color = RGB(217, 217, 217)
            .Borders.Weight = xlThin
        End With
        
        col = col + 1
        currentDate = DateAdd("m", 3, currentDate)
    Loop
    
    If col > yearStartCol Then
        ws.Range(ws.Cells(periodRow, yearStartCol), ws.Cells(periodRow, col - 1)).Merge
    End If
    
End Sub

Sub CreateYearlyScale(ws As Worksheet, startDate As Date, endDate As Date, _
                     startCol As Long, dateRow As Long, periodRow As Long, headerRow As Long)
    
    Dim currentYear As Integer
    Dim col As Long
    
    col = startCol
    currentYear = Year(startDate)
    
    Do While currentYear <= Year(endDate)
        ws.Cells(headerRow, col).Value = currentYear
        
        With ws.Cells(headerRow, col)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Size = 10
            .Font.Bold = True
            .ColumnWidth = 8
            .Borders.Weight = xlThin
        End With
        
        col = col + 1
        currentYear = currentYear + 1
    Loop
    
End Sub

Sub DrawGanttBars(ws As Worksheet, taskStartRow As Long, taskStartCol As Long, _
                 chartStartDate As Date, scaleType As String, _
                 taskColor As String, subtaskColor As String, _
                 excludeWeekends As Boolean, holidays() As Date, holidayCount As Integer)
    
    Dim lastRow As Long
    Dim row As Long
    Dim taskName As String
    Dim taskStart As Date
    Dim taskEnd As Date
    Dim startCol As Long
    Dim endCol As Long
    Dim indentLevel As Integer
    Dim barColor As Long
    Dim i As Long
    
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).row
    
    For row = taskStartRow To lastRow
        taskName = ws.Cells(row, 2).Value
        
        If taskName <> "" And ws.Cells(row, 4).Value <> "" And ws.Cells(row, 5).Value <> "" Then
            taskStart = CDate(ws.Cells(row, 4).Value)
            taskEnd = CDate(ws.Cells(row, 5).Value)
            
            indentLevel = GetIndentLevel(taskName)
            
            If indentLevel = 0 Then
                barColor = RGB(CLng("&H" & Right(taskColor, 2)), _
                             CLng("&H" & Mid(taskColor, 3, 2)), _
                             CLng("&H" & Left(taskColor, 2)))
                ws.Cells(row, 2).Font.Bold = True
            Else
                barColor = RGB(CLng("&H" & Right(subtaskColor, 2)), _
                             CLng("&H" & Mid(subtaskColor, 3, 2)), _
                             CLng("&H" & Left(subtaskColor, 2)))
            End If
            
            startCol = CalculateColumnPosition(taskStart, chartStartDate, scaleType, taskStartCol)
            endCol = CalculateColumnPosition(taskEnd, chartStartDate, scaleType, taskStartCol)
            
            If startCol > 0 And endCol > 0 And endCol >= startCol Then
                With ws.Range(ws.Cells(row, startCol), ws.Cells(row, endCol))
                    .Interior.Color = barColor
                    .Borders.Weight = xlThin
                    .Borders.Color = RGB(0, 0, 0)
                End With
            End If
        End If
    Next row
    
End Sub

Function CalculateColumnPosition(taskDate As Date, chartStartDate As Date, _
                                scaleType As String, taskStartCol As Long) As Long
    
    Dim diff As Long
    Dim weekDiff As Long
    Dim monthDiff As Long
    Dim quarterDiff As Long
    
    Select Case scaleType
        Case "HOUR"
            diff = (taskDate - chartStartDate) * 24
            CalculateColumnPosition = taskStartCol + diff
        Case "DAY"
            diff = taskDate - chartStartDate
            CalculateColumnPosition = taskStartCol + diff
        Case "WEEK"
            Dim startWeekDate As Date
            Dim taskWeekDate As Date
            startWeekDate = chartStartDate
            Do While Weekday(startWeekDate, vbMonday) <> 1
                startWeekDate = startWeekDate - 1
            Loop
            taskWeekDate = taskDate
            Do While Weekday(taskWeekDate, vbMonday) <> 1
                taskWeekDate = taskWeekDate - 1
            Loop
            weekDiff = (taskWeekDate - startWeekDate) / 7
            CalculateColumnPosition = taskStartCol + weekDiff
        Case "MONTH"
            monthDiff = DateDiff("m", chartStartDate, taskDate)
            CalculateColumnPosition = taskStartCol + monthDiff
        Case "QUARTER"
            quarterDiff = Int(DateDiff("m", chartStartDate, taskDate) / 3)
            CalculateColumnPosition = taskStartCol + quarterDiff
        Case "YEAR"
            diff = Year(taskDate) - Year(chartStartDate)
            CalculateColumnPosition = taskStartCol + diff
        Case Else
            diff = taskDate - chartStartDate
            CalculateColumnPosition = taskStartCol + diff
    End Select
    
End Function

Function GetIndentLevel(taskName As String) As Integer
    Dim i As Integer
    GetIndentLevel = 0
    
    For i = 1 To Len(taskName)
        If Mid(taskName, i, 1) = " " Then
            GetIndentLevel = GetIndentLevel + 1
        Else
            Exit For
        End If
    Next i
    
    GetIndentLevel = Int(GetIndentLevel / 2)
    
End Function

' Store parameters in sheet custom properties for auto-recalc
Sub StoreSheetParameters(ws As Worksheet, chartStartDate As Date, scaleType As String, _
                        taskColor As String, subtaskColor As String, _
                        excludeWeekends As Boolean, holidays() As Date, holidayCount As Integer)
    
    On Error Resume Next
    
    ws.CustomProperties.Add "ChartStartDate", CStr(chartStartDate)
    ws.CustomProperties.Add "ScaleType", scaleType
    ws.CustomProperties.Add "TaskColor", taskColor
    ws.CustomProperties.Add "SubtaskColor", subtaskColor
    ws.CustomProperties.Add "ExcludeWeekends", CStr(excludeWeekends)
    ws.CustomProperties.Add "HolidayCount", CStr(holidayCount)
    
    ' Store holidays as semicolon-separated string
    If holidayCount > 0 Then
        Dim holidayStr As String
        Dim i As Integer
        holidayStr = ""
        For i = 1 To holidayCount
            holidayStr = holidayStr & Format(holidays(i), "DD.MM.YYYY") & ";"
        Next i
        ws.CustomProperties.Add "Holidays", holidayStr
    Else
        ws.CustomProperties.Add "Holidays", ""
    End If
    
End Sub

Sub AddGenerateButton()
    Dim ws As Worksheet
    Dim btn As Button
    
    Set ws = ThisWorkbook.Worksheets("Parameters")
    
    On Error Resume Next
    ws.Buttons("btnGenerate").Delete
    On Error GoTo 0
    
    Set btn = ws.Buttons.Add(50, 50, 200, 30)
    btn.Name = "btnGenerate"
    btn.Caption = "Generate Gantt Chart"
    btn.OnAction = "GenerateGanttChart"
    btn.Font.Size = 11
    btn.Font.Bold = True
    
    MsgBox "Button added successfully!", vbInformation
    
End Sub
