Attribute VB_Name = "VerifyBLContentModule"
Sub VerifyBaselineContent()
    Dim reportWB As Workbook
    Dim pmtWB As Workbook
    Dim reportSheet As Worksheet
    Dim pmtSheet As Worksheet
    Dim wb As Workbook
    
    Dim baselineID As String
    Dim itemIDCol As Long
    Dim baselineCol As Long
    Dim pmtLastRow As Long
    Dim reportLastRow As Long
    Dim i As Long
    Dim itemID As String
    
    Dim pmtItems As Collection
    Dim reportItems As Collection
    Dim item As Variant
    Dim foundInPMT As Boolean
    Dim foundInReport As Boolean
    Dim newItemsAdded As Long
    Dim missingItemsHighlighted As Long
    
    On Error GoTo ErrorHandler
    
    ' Set report workbook (current workbook)
    Set reportWB = ThisWorkbook
    Set reportSheet = reportWB.Worksheets("Baseline content")
    
    ' Get baseline ID from Introduction sheet (assuming it's in C5)
    baselineID = reportWB.Worksheets("Introduction").Range("C5").Value
    
    If baselineID = "" Then
        MsgBox "No Baseline ID found in Introduction sheet, cell C5.", vbExclamation
        Exit Sub
    End If
    
    ' Find all PMT workbooks
    Dim pmtWorkbooks As Collection
    Set pmtWorkbooks = New Collection
    
    For Each wb In Workbooks
        If InStr(1, wb.Name, "PMT", vbTextCompare) > 0 And wb.Name <> reportWB.Name Then
            pmtWorkbooks.Add wb
        End If
    Next wb
    
    ' Check if any PMT workbooks found
    If pmtWorkbooks.Count = 0 Then
        MsgBox "No open workbook with 'PMT' in filename found." & vbCrLf & vbCrLf & _
               "Please open the PMT file and try again.", vbExclamation
        Exit Sub
    ElseIf pmtWorkbooks.Count = 1 Then
        ' Only one PMT workbook - use it
        Set pmtWB = pmtWorkbooks(1)
    Else
        ' Multiple PMT workbooks - let user choose
        Dim pmtList As String
        Dim pmtNum As String
        pmtList = "Multiple PMT workbooks found:" & vbCrLf & vbCrLf
        For i = 1 To pmtWorkbooks.Count
            pmtList = pmtList & i & ". " & pmtWorkbooks(i).Name & vbCrLf
        Next i
        pmtList = pmtList & vbCrLf & "Enter the number of the workbook to use:"
        
        pmtNum = InputBox(pmtList, "Select PMT Workbook", "1")
        
        If pmtNum = "" Or Not IsNumeric(pmtNum) Then
            MsgBox "Verification cancelled.", vbInformation
            Exit Sub
        End If
        
        If CLng(pmtNum) < 1 Or CLng(pmtNum) > pmtWorkbooks.Count Then
            MsgBox "Invalid selection.", vbExclamation
            Exit Sub
        End If
        
        Set pmtWB = pmtWorkbooks(CLng(pmtNum))
    End If
    
    ' Use "Technical Data" sheet in PMT workbook
    On Error Resume Next
    Set pmtSheet = pmtWB.Worksheets("Technical Data")
    On Error GoTo ErrorHandler
    
    If pmtSheet Is Nothing Then
        MsgBox "Sheet 'Technical Data' not found in PMT file: " & pmtWB.Name, vbExclamation
        Exit Sub
    End If
    
    ' Find "Item ID" column in PMT file (header in row 3)
    itemIDCol = 0
    Dim lastCol As Long
    lastCol = pmtSheet.Cells(3, pmtSheet.Columns.Count).End(xlToLeft).Column
    
    ' Search up to column 100 or last column with data, whichever is greater
    If lastCol < 100 Then lastCol = 100
    
    For i = 1 To lastCol
        Dim cellValue As String
        cellValue = Trim(UCase(pmtSheet.Cells(3, i).Value))
        
        ' Debug: Show what we're finding
        If cellValue <> "" And i >= 15 And i <= 25 Then
            Debug.Print "Column " & i & ": " & cellValue
        End If
        
        If cellValue = "ITEM ID" Then
            itemIDCol = i
            Exit For
        End If
    Next i
    
    If itemIDCol = 0 Then
        MsgBox "Column 'Item ID' not found in PMT file: " & pmtWB.Name, vbExclamation
        Exit Sub
    End If
    
    ' Find baseline column in PMT file (search row 4 for baseline ID)
    baselineCol = 0
    For i = 1 To pmtSheet.Cells(4, pmtSheet.Columns.Count).End(xlToLeft).Column
        If Trim(pmtSheet.Cells(4, i).Value) = baselineID Then
            baselineCol = i
            Exit For
        End If
    Next i
    
    If baselineCol = 0 Then
        MsgBox "Baseline ID '" & baselineID & "' not found in row 4 of PMT file:" & vbCrLf & pmtWB.Name & vbCrLf & " Add it as a column", vbExclamation
        Exit Sub
    End If
    
    ' Get items from PMT file (where column has "x" or "X")
    Set pmtItems = New Collection
    pmtLastRow = pmtSheet.Cells(pmtSheet.Rows.Count, itemIDCol).End(xlUp).Row
    
    For i = 7 To pmtLastRow  ' Start from row 7 (rows 1-6 are headers)
        If UCase(Trim(pmtSheet.Cells(i, baselineCol).Value)) = "X" Then
            itemID = Trim(pmtSheet.Cells(i, itemIDCol).Value)
            If itemID <> "" Then
                On Error Resume Next
                pmtItems.Add itemID, CStr(itemID)  ' Use item ID as key to avoid duplicates
                On Error GoTo ErrorHandler
            End If
        End If
    Next i
    
    ' Get items from Baseline Report
    Set reportItems = New Collection
    
    ' Find "Item ID" column in report (row 4 is header)
    Dim reportItemIDCol As Long
    reportItemIDCol = 0
    For i = 1 To reportSheet.Cells(4, reportSheet.Columns.Count).End(xlToLeft).Column
        If Trim(UCase(reportSheet.Cells(4, i).Value)) = "ITEM ID" Then
            reportItemIDCol = i
            Exit For
        End If
    Next i
    
    If reportItemIDCol = 0 Then
        MsgBox "Column 'Item ID' not found in Baseline content sheet (row 4).", vbExclamation
        Exit Sub
    End If
    
    ' Find last row with data in Item ID column (search downward from row 5)
    reportLastRow = 4  ' Start at header row
    For i = 5 To 1000  ' Check up to row 1000
        If Trim(reportSheet.Cells(i, reportItemIDCol).Value) = "" Then
            ' Found first empty cell - this is where we stop
            reportLastRow = i - 1
            Exit For
        End If
    Next i
    
    ' If no empty cell found (all 1000 rows have data), use row 1000
    If reportLastRow = 4 Then
        ' Check if row 5 is empty (table is empty)
        If Trim(reportSheet.Cells(5, reportItemIDCol).Value) = "" Then
            reportLastRow = 4  ' Table is empty, last row is header
        Else
            reportLastRow = 1000  ' Assume data goes to row 1000
        End If
    End If
    
    For i = 5 To reportLastRow  ' Start from row 5 (row 4 is header)
        itemID = Trim(reportSheet.Cells(i, reportItemIDCol).Value)
        If itemID <> "" Then
            On Error Resume Next
            reportItems.Add itemID, CStr(itemID)
            On Error GoTo ErrorHandler
        End If
    Next i
    
    ' Clear any previous highlighting
    If reportLastRow > 4 Then
        reportSheet.Rows("5:" & reportLastRow).Interior.ColorIndex = xlNone
    End If
    
    newItemsAdded = 0
    missingItemsHighlighted = 0
    
    ' Check for items in PMT that are missing in Report (add them)
    For Each item In pmtItems
        foundInReport = False
        For i = 5 To reportLastRow
            If Trim(reportSheet.Cells(i, reportItemIDCol).Value) = item Then
                foundInReport = True
                Exit For
            End If
        Next i
        
        If Not foundInReport Then
            ' Find the row in PMT sheet for this item
            Dim pmtRow As Long
            pmtRow = 0
            For i = 7 To pmtLastRow
                If Trim(pmtSheet.Cells(i, itemIDCol).Value) = item Then
                    pmtRow = i
                    Exit For
                End If
            Next i
            
            If pmtRow > 0 Then
                ' Add new row
                reportLastRow = reportLastRow + 1
                
                ' Copy five columns: one before Item ID + Item ID + three after
                ' Column before Item ID
                reportSheet.Cells(reportLastRow, reportItemIDCol - 1).Value = pmtSheet.Cells(pmtRow, itemIDCol - 1).Value
                ' Item ID column
                reportSheet.Cells(reportLastRow, reportItemIDCol).Value = pmtSheet.Cells(pmtRow, itemIDCol).Value
                ' Three columns after Item ID
                reportSheet.Cells(reportLastRow, reportItemIDCol + 1).Value = pmtSheet.Cells(pmtRow, itemIDCol + 1).Value
                reportSheet.Cells(reportLastRow, reportItemIDCol + 2).Value = pmtSheet.Cells(pmtRow, itemIDCol + 2).Value
                reportSheet.Cells(reportLastRow, reportItemIDCol + 3).Value = pmtSheet.Cells(pmtRow, itemIDCol + 3).Value
                
                ' Highlight the new row in green
                reportSheet.Rows(reportLastRow).Interior.Color = RGB(144, 238, 144)  ' Light green
                newItemsAdded = newItemsAdded + 1
            End If
        End If
    Next item
    
    ' Check for items in Report that are missing in PMT (highlight them)
    For i = 5 To reportLastRow
        itemID = Trim(reportSheet.Cells(i, reportItemIDCol).Value)
        If itemID <> "" Then
            foundInPMT = False
            For Each item In pmtItems
                If item = itemID Then
                    foundInPMT = True
                    Exit For
                End If
            Next item
            
            If Not foundInPMT Then
                ' Highlight row in red
                reportSheet.Rows(i).Interior.Color = RGB(255, 200, 200)  ' Light red
                missingItemsHighlighted = missingItemsHighlighted + 1
            End If
        End If
    Next i
    
    ' Summary message
    Dim summaryMsg As String
    summaryMsg = "Baseline Content Verification Complete!" & vbCrLf & vbCrLf & _
                 "Baseline ID: " & baselineID & vbCrLf & _
                 "PMT File: " & pmtWB.Name & vbCrLf & vbCrLf & _
                 "Items in PMT baseline: " & pmtItems.Count & vbCrLf & _
                 "Items in Report: " & reportItems.Count & vbCrLf & vbCrLf
    
    If newItemsAdded > 0 Then
        summaryMsg = summaryMsg & "? " & newItemsAdded & " new item(s) added (highlighted in GREEN)" & vbCrLf
    End If
    
    If missingItemsHighlighted > 0 Then
        summaryMsg = summaryMsg & "? " & missingItemsHighlighted & " item(s) in report but not in PMT (highlighted in RED)" & vbCrLf
    End If
    
    If newItemsAdded = 0 And missingItemsHighlighted = 0 Then
        summaryMsg = summaryMsg & "? All items are synchronized - no changes needed!"
    End If
    
    MsgBox summaryMsg, vbInformation, "Verification Complete"
    
    ' Save the workbook
    reportWB.Save
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error: " & Err.Description & vbCrLf & "Line: " & Erl, vbCritical
End Sub



