Attribute VB_Name = "StatusToBLPlanModule"
Sub TransferStatusToBaselinePlan()
    Dim sourceWB As Workbook
    Dim targetWB As Workbook
    Dim sourceSheet As Worksheet
    Dim targetSheet As Worksheet
    Dim statusValue As String
    Dim baselineID As String
    Dim baselineRev As String
    Dim wb As Workbook
    Dim foundWorkbook As Boolean
    Dim lastRow As Long
    Dim i As Long
    Dim foundRow As Long
    Dim matchFound As Boolean
    
    On Error GoTo ErrorHandler
    
    ' Set source workbook (current workbook)
    Set sourceWB = ThisWorkbook
    Set sourceSheet = sourceWB.Worksheets("Introduction")
    
    ' Get values from Introduction sheet
    statusValue = sourceSheet.Range("C7").Value
    baselineID = sourceSheet.Range("C5").Value
    baselineRev = sourceSheet.Range("C6").Value
    
    ' Validate inputs
    If statusValue = "" Then
        MsgBox "No status found in cell C7. Nothing to transfer.", vbExclamation, "Missing Status"
        Exit Sub
    End If
    
    If baselineID = "" Then
        MsgBox "No Baseline ID found in cell C5. Cannot locate target row.", vbExclamation, "Missing ID"
        Exit Sub
    End If
    
    If baselineRev = "" Then
        MsgBox "No Baseline Revision found in cell C6. Cannot locate target row.", vbExclamation, "Missing Revision"
        Exit Sub
    End If
    
    ' Search for open workbook starting with "PL3503 Baseline Plan"
    foundWorkbook = False
    For Each wb In Workbooks
        If Left(wb.Name, 20) = "PL3503 Baseline Plan" And wb.Name <> sourceWB.Name Then
            Set targetWB = wb
            foundWorkbook = True
            Exit For
        End If
    Next wb
    
    ' If no matching workbook found
    If Not foundWorkbook Then
        MsgBox "No open workbook starting with 'PL3503 Baseline Plan' found." & vbCrLf & vbCrLf & _
               "Please open the Baseline Plan workbook and try again.", _
               vbExclamation, "Target Workbook Not Found"
        Exit Sub
    End If
    
    ' Use the first (or active) sheet in target workbook
    ' Change this if you need a specific sheet name
    Set targetSheet = targetWB.Sheets(1)
    
    ' Find last row with data in column A
    lastRow = targetSheet.Cells(targetSheet.Rows.Count, "A").End(xlUp).Row
    
    ' Search for matching row (ID in column A AND Revision in column B)
    matchFound = False
    foundRow = 0
    
    For i = 1 To lastRow
        ' Check if both ID (column A) and Revision (column B) match
        If targetSheet.Cells(i, 1).Value = baselineID And _
           targetSheet.Cells(i, 2).Value = baselineRev Then
            foundRow = i
            matchFound = True
            Exit For
        End If
    Next i
    
    ' If no match found
    If Not matchFound Then
        MsgBox "No matching row found in '" & targetWB.Name & "'." & vbCrLf & vbCrLf & _
               "Looking for:" & vbCrLf & _
               "Baseline ID: " & baselineID & " (Column A)" & vbCrLf & _
               "Revision: " & baselineRev & " (Column B)", _
               vbExclamation, "No Match Found"
        Exit Sub
    End If
    
    ' Find "Status" column (search row 2 for "Status" header)
    Dim statusCol As Long
    statusCol = 0
    
    Dim j As Long
    For j = 1 To targetSheet.Cells(2, targetSheet.Columns.Count).End(xlToLeft).Column
        If Trim(UCase(targetSheet.Cells(2, j).Value)) = "STATUS" Then
            statusCol = j
            Exit For
        End If
    Next j
    
    If statusCol = 0 Then
        MsgBox "Column 'Status' not found in row 2 of sheet: " & targetSheet.Name, vbExclamation
        Exit Sub
    End If
    
    ' Write status to the Status column
    targetSheet.Cells(foundRow, statusCol).Value = statusValue
    
    ' Optional: Highlight the updated cell
    targetSheet.Cells(foundRow, statusCol).Interior.Color = RGB(255, 255, 200)  ' Light yellow

    ' Save target workbook
    targetWB.Save
    
    ' Success message
    MsgBox "Status '" & statusValue & "' successfully transferred to:" & vbCrLf & vbCrLf & _
           "Workbook: " & targetWB.Name & vbCrLf & _
           "Sheet: " & targetSheet.Name & vbCrLf & _
           "Row: " & foundRow & vbCrLf & _
           "Cell: " & targetSheet.Cells(foundRow, 9).Address & vbCrLf & vbCrLf & _
           "Matched ID: " & baselineID & vbCrLf & _
           "Matched Revision: " & baselineRev, _
           vbInformation, "Transfer Successful"
    
    ' Optional: Activate target workbook and show the updated cell
    targetWB.Activate
    targetSheet.Activate
    targetSheet.Cells(foundRow, 9).Select
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error: " & Err.Description, vbCritical, "Error"
End Sub



