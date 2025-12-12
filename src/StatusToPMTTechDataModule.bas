Attribute VB_Name = "StatusToPMTTechDataModule"
Sub TransferStatusToTechnicalData()
    Dim sourceWB As Workbook
    Dim targetWB As Workbook
    Dim sourceSheet As Worksheet
    Dim targetSheet As Worksheet
    Dim valueToTransfer As String
    Dim baselineID As String
    Dim foundCell As Range
    Dim targetRow As Long
    Dim targetCol As Long
    Dim wb As Workbook
    Dim foundPMT As Boolean
    
    On Error GoTo ErrorHandler
    
    ' Set source workbook (current workbook)
    Set sourceWB = ThisWorkbook
    Set sourceSheet = sourceWB.Worksheets("Introduction")
    
    ' Get value from C7
    valueToTransfer = sourceSheet.Range("C7").Value
    
    ' Get baseline ID to search for
    baselineID = sourceSheet.Range("C5").Value  ' Change this to the correct cell if needed
    
    ' Check if values are empty
    If valueToTransfer = "" Then
        MsgBox "No value found in cell C7. Nothing to transfer.", vbExclamation
        Exit Sub
    End If
    
    If baselineID = "" Then
        MsgBox "No baseline ID found in cell C5. Cannot search for target location.", vbExclamation
        Exit Sub
    End If
    
 ' Find all workbooks with "PMT" in the name
    Set pmtWorkbooks = New Collection
    For Each wb In Workbooks
        If InStr(1, wb.Name, "PMT", vbTextCompare) > 0 And wb.Name <> sourceWB.Name Then
            pmtWorkbooks.Add wb
        End If
    Next wb
    
    ' Check how many PMT workbooks found
    If pmtWorkbooks.Count = 0 Then
        MsgBox "No open workbook with 'PMT' in the filename found." & vbCrLf & vbCrLf & _
               "Please open the target workbook and try again.", _
               vbExclamation, "Target Workbook Not Found"
        Exit Sub
    ElseIf pmtWorkbooks.Count = 1 Then
        ' Only one PMT workbook - use it
        Set targetWB = pmtWorkbooks(1)
    Else
        ' Multiple PMT workbooks - let user choose
        Dim wbList As String
        wbList = "Multiple workbooks with 'PMT' found:" & vbCrLf & vbCrLf
        For i = 1 To pmtWorkbooks.Count
            wbList = wbList & i & ". " & pmtWorkbooks(i).Name & vbCrLf
        Next i
        wbList = wbList & vbCrLf & "Enter the number of the workbook to use:"
        
        selectedWB = InputBox(wbList, "Select Target Workbook", "1")
        
        If selectedWB = "" Or Not IsNumeric(selectedWB) Then
            MsgBox "Transfer cancelled.", vbInformation
            Exit Sub
        End If
        
        If CLng(selectedWB) < 1 Or CLng(selectedWB) > pmtWorkbooks.Count Then
            MsgBox "Invalid selection.", vbExclamation
            Exit Sub
        End If
        
        Set targetWB = pmtWorkbooks(CLng(selectedWB))
    End If
    
    ' Check if "Technical Data" sheet exists
    On Error Resume Next
    Set targetSheet = targetWB.Worksheets("Technical Data")
    On Error GoTo ErrorHandler
    
    If targetSheet Is Nothing Then
        MsgBox "Sheet 'Technical Data' not found in workbook: " & targetWB.Name, vbExclamation
        Exit Sub
    End If
    
    ' Search for baseline ID in the target sheet (searching in row 1)
    Set foundCell = targetSheet.Rows(4).Find(What:=baselineID, LookIn:=xlValues, LookAt:=xlWhole)
    
    If foundCell Is Nothing Then
        MsgBox "Baseline ID '" & baselineID & "' not found in row 4 of 'Technical Data' sheet." & vbCrLf & vbCrLf & _
               "Target workbook: " & targetWB.Name, vbExclamation
        Exit Sub
    End If
    
    ' Get column of found cell
    targetCol = foundCell.Column
    
    ' Get row above the found cell
    targetRow = foundCell.Row - 1
    
    ' Check if target row is valid (not above row 1)
    If targetRow < 1 Then
        MsgBox "Cannot copy to row above. Baseline ID is in row 1.", vbExclamation
        Exit Sub
    End If
    
    ' Copy value to target cell
    targetSheet.Cells(targetRow, targetCol).Value = valueToTransfer
    
    ' Optional: Save target workbook
    targetWB.Save
    
    ' Success message
    MsgBox "Value '" & valueToTransfer & "' successfully transferred to:" & vbCrLf & _
           "Workbook: " & targetWB.Name & vbCrLf & _
           "Sheet: Technical Data" & vbCrLf & _
           "Cell: " & targetSheet.Cells(targetRow, targetCol).Address, _
           vbInformation, "Transfer Successful"
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error: " & Err.Description, vbCritical, "Error"
End Sub





