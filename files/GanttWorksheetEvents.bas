Attribute VB_Name = "GanttWorksheetEvents"
Option Explicit

' ===================================================
' WORKSHEET CHANGE HANDLER
' This module handles changes to Gantt chart sheets
' ===================================================

' This will be called from each Gantt sheet's Worksheet_Change event
Public Sub OnGanttCellChange(ws As Worksheet, Target As Range)
    
    On Error Resume Next
    
    ' Only react to single cell changes in columns C, D, or E (Duration, Start, End)
    If Target.Column < 3 Or Target.Column > 5 Then Exit Sub
    If Target.Row < 4 Then Exit Sub
    If Target.Cells.Count > 1 Then Exit Sub
    
    ' Don't react if cell is empty
    If Target.Value = "" Then Exit Sub
    
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    
    Dim row As Long
    Dim chartStartDate As Date
    Dim scaleType As String
    Dim taskColor As String
    Dim subtaskColor As String
    Dim excludeWeekends As Boolean
    Dim holidays() As Date
    Dim holidayCount As Integer
    Dim taskStartCol As Long
    
    row = Target.row
    taskStartCol = 7
    
    ' Read parameters from custom properties
    On Error Resume Next
    chartStartDate = CDate(ws.CustomProperties("ChartStartDate").Value)
    scaleType = ws.CustomProperties("ScaleType").Value
    taskColor = ws.CustomProperties("TaskColor").Value
    subtaskColor = ws.CustomProperties("SubtaskColor").Value
    excludeWeekends = (ws.CustomProperties("ExcludeWeekends").Value = "True")
    holidayCount = CInt(ws.CustomProperties("HolidayCount").Value)
    
    If Err.Number <> 0 Then
        ' Custom properties not found - this is not a generated Gantt sheet
        Application.EnableEvents = True
        Application.ScreenUpdating = True
        Exit Sub
    End If
    On Error GoTo 0
    
    ' Parse holidays
    If holidayCount > 0 Then
        Dim holidayStr As String
        Dim holidayArr() As String
        Dim i As Integer
        holidayStr = ws.CustomProperties("Holidays").Value
        holidayArr = Split(holidayStr, ";")
        ReDim holidays(1 To holidayCount)
        For i = 1 To holidayCount
            If holidayArr(i - 1) <> "" Then
                holidays(i) = CDate(holidayArr(i - 1))
            End If
        Next i
    End If
    
    ' Determine what to recalculate based on which cell changed
    Select Case Target.Column
        Case 3 ' Duration (C) changed
            If ws.Cells(row, 4).Value <> "" And Target.Value <> "" Then
                ' User changed Duration → Calculate new End Date
                Dim durationDays As Long
                durationDays = ExtractDurationDays(CStr(Target.Value))
                
                If durationDays > 0 Then
                    Dim newEndDate As Date
                    newEndDate = CalculateEndDateFromDuration(CDate(ws.Cells(row, 4).Value), _
                                                              durationDays, excludeWeekends, holidays, holidayCount)
                    ws.Cells(row, 5).Value = newEndDate
                End If
            End If
            
        Case 4, 5 ' Start (D) or End (E) changed
            If ws.Cells(row, 4).Value <> "" And ws.Cells(row, 5).Value <> "" Then
                ' User changed Start or End → Calculate new Duration
                Dim workingDays As Long
                workingDays = CalculateWorkingDaysBetween(CDate(ws.Cells(row, 4).Value), _
                                                         CDate(ws.Cells(row, 5).Value), _
                                                         excludeWeekends, holidays, holidayCount)
                ws.Cells(row, 3).Value = workingDays & " days"
            End If
    End Select
    
    ' Redraw Gantt bar for this row
    Call RedrawSingleGanttBar(ws, row, taskStartCol, chartStartDate, scaleType, taskColor, subtaskColor)
    
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    
End Sub

' Extract number of days from "X days" text
Private Function ExtractDurationDays(durationText As String) As Long
    Dim numStr As String
    Dim i As Integer
    
    numStr = ""
    For i = 1 To Len(durationText)
        If IsNumeric(Mid(durationText, i, 1)) Then
            numStr = numStr & Mid(durationText, i, 1)
        ElseIf numStr <> "" Then
            Exit For
        End If
    Next i
    
    If numStr <> "" Then
        ExtractDurationDays = CLng(numStr)
    Else
        ExtractDurationDays = 0
    End If
End Function

' Calculate working days between two dates
Private Function CalculateWorkingDaysBetween(startDate As Date, endDate As Date, _
                                             excludeWeekends As Boolean, holidays() As Date, _
                                             holidayCount As Integer) As Long
    
    Dim currentDate As Date
    Dim days As Long
    Dim i As Integer
    Dim isHoliday As Boolean
    Dim isWeekend As Boolean
    
    days = 0
    currentDate = startDate
    
    Do While currentDate <= endDate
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
        
        If Not isHoliday Then
            If excludeWeekends Then
                If Not isWeekend Then
                    days = days + 1
                End If
            Else
                days = days + 1
            End If
        End If
        
        currentDate = currentDate + 1
    Loop
    
    CalculateWorkingDaysBetween = days
End Function

' Calculate end date from start date + duration
Private Function CalculateEndDateFromDuration(startDate As Date, durationDays As Long, _
                                              excludeWeekends As Boolean, holidays() As Date, _
                                              holidayCount As Integer) As Date
    
    Dim currentDate As Date
    Dim daysAdded As Long
    Dim i As Integer
    Dim isHoliday As Boolean
    Dim isWeekend As Boolean
    
    currentDate = startDate
    daysAdded = 0
    
    Do While daysAdded < durationDays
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
        
        If Not isHoliday Then
            If excludeWeekends Then
                If Not isWeekend Then
                    daysAdded = daysAdded + 1
                End If
            Else
                daysAdded = daysAdded + 1
            End If
        End If
        
        If daysAdded >= durationDays Then
            CalculateEndDateFromDuration = currentDate
            Exit Function
        End If
        
        currentDate = currentDate + 1
    Loop
    
    CalculateEndDateFromDuration = currentDate
End Function

' Redraw Gantt bar for a single row
Private Sub RedrawSingleGanttBar(ws As Worksheet, row As Long, taskStartCol As Long, _
                                chartStartDate As Date, scaleType As String, _
                                taskColor As String, subtaskColor As String)
    
    Dim taskName As String
    Dim taskStart As Date
    Dim taskEnd As Date
    Dim startCol As Long
    Dim endCol As Long
    Dim indentLevel As Integer
    Dim barColor As Long
    Dim lastCol As Long
    
    taskName = ws.Cells(row, 2).Value
    
    ' Find last column
    lastCol = ws.Cells(3, ws.Columns.Count).End(xlToLeft).Column
    
    ' Clear existing bar
    If lastCol >= taskStartCol Then
        ws.Range(ws.Cells(row, taskStartCol), ws.Cells(row, lastCol)).Interior.ColorIndex = xlNone
        ws.Range(ws.Cells(row, taskStartCol), ws.Cells(row, lastCol)).Borders.LineStyle = xlNone
    End If
    
    ' Draw new bar if dates are valid
    If taskName <> "" And ws.Cells(row, 4).Value <> "" And ws.Cells(row, 5).Value <> "" Then
        On Error Resume Next
        taskStart = CDate(ws.Cells(row, 4).Value)
        taskEnd = CDate(ws.Cells(row, 5).Value)
        
        If Err.Number <> 0 Then Exit Sub
        On Error GoTo 0
        
        indentLevel = GetIndentLevel(taskName)
        
        If indentLevel = 0 Then
            barColor = RGB(CLng("&H" & Right(taskColor, 2)), _
                         CLng("&H" & Mid(taskColor, 3, 2)), _
                         CLng("&H" & Left(taskColor, 2)))
        Else
            barColor = RGB(CLng("&H" & Right(subtaskColor, 2)), _
                         CLng("&H" & Mid(subtaskColor, 3, 2)), _
                         CLng("&H" & Left(subtaskColor, 2)))
        End If
        
        startCol = CalculateColumnPosition(taskStart, chartStartDate, scaleType, taskStartCol)
        endCol = CalculateColumnPosition(taskEnd, chartStartDate, scaleType, taskStartCol)
        
        If startCol > 0 And endCol > 0 And endCol >= startCol And endCol <= lastCol Then
            With ws.Range(ws.Cells(row, startCol), ws.Cells(row, endCol))
                .Interior.Color = barColor
                .Borders.Weight = xlThin
                .Borders.Color = RGB(0, 0, 0)
            End With
        End If
    End If
    
End Sub

Private Function GetIndentLevel(taskName As String) As Integer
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

Private Function CalculateColumnPosition(taskDate As Date, chartStartDate As Date, _
                                        scaleType As String, taskStartCol As Long) As Long
    
    Dim diff As Long
    Dim weekDiff As Long
    Dim monthDiff As Long
    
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
            Dim quarterDiff As Long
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
