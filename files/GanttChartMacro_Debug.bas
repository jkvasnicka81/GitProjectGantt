Attribute VB_Name = "GanttChartMacro_Debug"
Option Explicit

' DEBUG PROCEDURE - Run this to check if Worksheet_Change was installed
Sub CheckWorksheetChangeInstalled()
    
    Dim ws As Worksheet
    Dim vbComp As Object
    Dim codeModule As Object
    Dim lineCount As Long
    Dim i As Long
    Dim foundEvent As Boolean
    
    ' Check active sheet
    Set ws = ActiveSheet
    
    On Error Resume Next
    Set vbComp = ThisWorkbook.VBProject.VBComponents(ws.CodeName)
    
    If Err.Number <> 0 Then
        MsgBox "ERROR: Cannot access VBA Project!" & vbLf & vbLf & _
               "You need to enable:" & vbLf & _
               "File → Options → Trust Center → Trust Center Settings → Macro Settings" & vbLf & _
               "☑ Trust access to the VBA project object model", vbCritical
        Exit Sub
    End If
    On Error GoTo 0
    
    Set codeModule = vbComp.CodeModule
    lineCount = codeModule.CountOfLines
    
    foundEvent = False
    For i = 1 To lineCount
        If InStr(codeModule.Lines(i, 1), "Worksheet_Change") > 0 Then
            foundEvent = True
            Exit For
        End If
    Next i
    
    If foundEvent Then
        MsgBox "✅ GOOD NEWS!" & vbLf & vbLf & _
               "Worksheet_Change event IS installed on sheet: " & ws.Name & vbLf & vbLf & _
               "The sheet has " & lineCount & " lines of code." & vbLf & vbLf & _
               "If auto-recalc still doesn't work, check:" & vbLf & _
               "1. Application.EnableEvents = True" & vbLf & _
               "2. Try changing Duration or Start/End manually", vbInformation
    Else
        MsgBox "❌ PROBLEM FOUND!" & vbLf & vbLf & _
               "Worksheet_Change event is NOT installed on sheet: " & ws.Name & vbLf & vbLf & _
               "Solution:" & vbLf & _
               "1. Delete this sheet" & vbLf & _
               "2. Generate a new Gantt Chart" & vbLf & vbLf & _
               "Note: The sheet has " & lineCount & " lines of code (should have ~17)", vbCritical
    End If
    
End Sub

' Check if EnableEvents is True
Sub CheckEnableEvents()
    If Application.EnableEvents Then
        MsgBox "✅ Application.EnableEvents = TRUE" & vbLf & vbLf & _
               "Events are enabled and should work.", vbInformation
    Else
        MsgBox "❌ Application.EnableEvents = FALSE" & vbLf & vbLf & _
               "This is why auto-recalc doesn't work!" & vbLf & vbLf & _
               "Fix: Run this in Immediate Window (Ctrl+G):" & vbLf & _
               "Application.EnableEvents = True", vbCritical
    End If
End Sub

' Fix: Enable events
Sub FixEnableEvents()
    Application.EnableEvents = True
    MsgBox "✅ FIXED!" & vbLf & vbLf & _
           "Application.EnableEvents = TRUE" & vbLf & vbLf & _
           "Try changing Duration or dates now.", vbInformation
End Sub

' Manual test of HandleCellChange
Sub TestHandleCellChange()
    Dim ws As Worksheet
    Dim testCell As Range
    
    Set ws = ActiveSheet
    Set testCell = ws.Range("D5") ' Start date of row 5
    
    MsgBox "Testing HandleCellChange for cell D5..." & vbLf & vbLf & _
           "This will simulate a change event.", vbInformation
    
    On Error GoTo ErrorHandler
    Call GanttChartMacro.HandleCellChange(ws, testCell)
    
    MsgBox "✅ Test completed!" & vbLf & vbLf & _
           "Check if Duration was recalculated in row 5.", vbInformation
    Exit Sub
    
ErrorHandler:
    MsgBox "❌ ERROR during test:" & vbLf & vbLf & _
           Err.Description & vbLf & _
           "Error number: " & Err.Number, vbCritical
End Sub
