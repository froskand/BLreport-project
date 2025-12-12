Attribute VB_Name = "SaveAsModule"
Sub ButtonSaveAs_Click()
    Dim strNewFileName As String
    Dim strDocID As String
    Dim strDocRev As String
    Dim strPath As String
    Dim strTemplatePath As String
    Dim fso As Object
    Dim shp As Shape
    Dim buttonFound As Boolean
    
    On Error GoTo Failure
    
    ' Store the template file path before SaveAs
    strTemplatePath = ThisWorkbook.FullName
    
    ' Get document information from Introduction sheet
    With ThisWorkbook.Worksheets("Introduction")
        strDocID = .Range("C5").Value
        strDocRev = .Range("C6").Value
    End With
    
    ' Validate required fields
    If strDocID = "" Or IsEmpty(strDocID) Then
        MsgBox "Error: No Document ID found!" & Chr(13) & Chr(13) & _
               "Please enter a Document ID in cell C5 of the Introduction sheet.", _
               vbCritical, "Missing Document ID"
        Exit Sub
    End If
    
    If strDocRev = "" Or IsEmpty(strDocRev) Then
        MsgBox "Error: No revision number found!" & Chr(13) & Chr(13) & _
               "Please enter a revision number in cell C6 of the Introduction sheet.", _
               vbCritical, "Missing Revision Number"
        Exit Sub
    End If
    
    ' Get the workbook path
    strPath = ThisWorkbook.Path
        
    ' Create FileSystemObject
    Set fso = CreateObject("Scripting.FileSystemObject")

    
    ' Check if file is on SharePoint/OneDrive (starts with http)
    If Left(strPath, 4) = "http" Then
        ' File is on SharePoint - let user choose save location
        ' Set local path for SharePoint files
        strPath = Environ("userprofile") & "\Documents\PL3503"
        
        ' Create folder if it doesn't exist
        If Not fso.FolderExists(strPath) Then
            On Error Resume Next
            fso.CreateFolder strPath
            On Error GoTo Failure
            
            If Not fso.FolderExists(strPath) Then
                MsgBox "Error: Could not create folder!" & Chr(13) & Chr(13) & _
                       "Path: " & strPath & Chr(13) & Chr(13) & _
                       "Please create this folder manually or choose a different location.", _
                       vbCritical, "Folder Creation Failed"
                GoTo Done
            End If
        End If

    End If
    
    ' Build new filename: "PL3503 DocID + "rev" + Revision + "Baseline Report.xlsm"
    strNewFileName = strPath & "\PL3503 " & strDocID & " rev " & strDocRev & " BaselineReport.xlsm"
    
    ' Check if file already exists
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(strNewFileName) Then
        MsgBox "A file with this name already exists:" & Chr(13) & Chr(13) & _
               strNewFileName & Chr(13) & Chr(13) & _
               "Please update the revision number in cell C6 of the Introduction sheet.", _
               vbExclamation, "File Already Exists"
        Exit Sub
    End If
    
    ' Confirm save
    If MsgBox("Do you want to save this workbook with the following name?" & Chr(13) & Chr(13) & _
              strNewFileName & Chr(13) & Chr(13) & _
              "Path length: " & Len(strNewFileName) & " characters", _
              vbOKCancel + vbQuestion, "Save Workbook As") = vbCancel Then
        Exit Sub
    End If
    
    ' Save the workbook with new name (this creates a copy and makes it the active workbook)
    ThisWorkbook.SaveAs Filename:=strNewFileName, FileFormat:=xlOpenXMLWorkbookMacroEnabled
    
    ' Now ThisWorkbook refers to the newly saved file
    ' Remove the "Save As" button from the Introduction sheet in the new file
    On Error Resume Next
    buttonFound = False
    For Each shp In ThisWorkbook.Worksheets("Introduction").Shapes
        ' Check if OnAction contains ButtonSaveAs_Click (checks if it's the SaveAs button)
        If InStr(1, shp.OnAction, "ButtonSaveAs_Click", vbTextCompare) > 0 Then
            shp.Delete
            buttonFound = True
            Exit For
        End If
    Next shp
    On Error GoTo Failure
    
    ' Save the new workbook after removing the button
    ThisWorkbook.Save
    
    ' Verify file was created
    If fso.FileExists(strNewFileName) Then
        MsgBox "Workbook saved successfully!" & Chr(13) & Chr(13) & strNewFileName & Chr(13) & Chr(13) & _
               "The 'Save As' button has been removed from the new file.", vbInformation, "Success"
    Else
        MsgBox "Error: Workbook was not saved successfully!" & Chr(13) & Chr(13) & _
               "Expected location: " & strNewFileName, vbCritical, "Save Failed"
        Exit Sub
    End If
    
    ' Open the template file again and close it
    'Application.DisplayAlerts = False
    'Workbooks.Open strTemplatePath
    'Workbooks(Dir(strTemplatePath)).Close SaveChanges:=False
    'Application.DisplayAlerts = True
    
    ' The new workbook remains open
    ' Select the Introduction sheet
    ThisWorkbook.Worksheets("Introduction").Select
    
Done:
    ThisWorkbook.Sheets("Introduction").Select
    Exit Sub
    
Failure:
    MsgBox "Failed to save workbook: " & Err.Description, vbCritical, "Error"
    Application.DisplayAlerts = True
End Sub

