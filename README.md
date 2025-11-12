# MACRO
AUTOMATON

TransferNCRData_MatchF4()
    Dim fd As FileDialog
    Dim selectedFile As String
    Dim wbSource As Workbook
    Dim wbDest As Workbook
    Dim wsSource As Worksheet
    Dim wsDest As Worksheet
    Dim trackerNumber As String
    Dim targetRow As Long
    Dim cell As Range
    Dim found As Boolean

    On Error GoTo TransferError

    ' Set destination workbook and sheet
    Set wbDest = ThisWorkbook
    Set wsDest = wbDest.Sheets("NCR Log")

    ' File picker
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "Select the NCR Form"
    fd.InitialFileName = "Y:\QA\INTERNAL\NCR\Non Conformance Report\NCR 2025\"
    fd.AllowMultiSelect = False

    If fd.Show <> -1 Then
        MsgBox "No file selected. Operation cancelled.", vbExclamation
        Exit Sub
    End If

    selectedFile = fd.SelectedItems(1)
    Set wbSource = Workbooks.Open(selectedFile, ReadOnly:=True)

    ' Assuming data is on the first sheet, or modify if needed
    Set wsSource = wbSource.Sheets(1)

    ' Read tracker number from F4 (handle merged cells)
    trackerNumber = Trim(wsSource.Range("B3").MergeArea.Cells(1, 1).Value)
    If trackerNumber = "" Then
        MsgBox "No tracker number found in source file at B3.", vbExclamation
        wbSource.Close False
        Exit Sub
    End If

    ' Search for tracker number in Column A of the NCR Log
    found = False
    For Each cell In wsDest.Range("A1:A" & wsDest.Cells(wsDest.Rows.Count, "A").End(xlUp).Row)
        If Trim(cell.Value) = trackerNumber Then
            targetRow = cell.Row
            found = True
            Exit For
        End If
    Next cell

    If Not found Then
        MsgBox "? Tracker number '" & trackerNumber & "' not found in Column A of 'NCR Log'.", vbCritical
        wbSource.Close False
        Exit Sub
    End If

    ' Transfer data into AB, AC, AD in matched row
    With wsDest
        .Cells(targetRow, "AB").Value = wsSource.Range("A29").MergeArea.Cells(1, 1).Value
        .Cells(targetRow, "AC").Value = wsSource.Range("A37").MergeArea.Cells(1, 1).Value
        .Cells(targetRow, "AD").Value = wsSource.Range("A45").MergeArea.Cells(1, 1).Value
        
    End With

    wbSource.Close SaveChanges:=False

    MsgBox "? Data transferred to row " & targetRow & " for tracker '" & trackerNumber & "'.", vbInformation
    Exit Sub

TransferError:
    MsgBox "? Error: " & Err.Description, vbCritical
End Sub














Function SheetWithMatchingB3(wb As Workbook, tracker As String) As Worksheet
    Dim sht As Worksheet
    For Each sht In wb.Sheets
        On Error Resume Next
        If Trim(sht.Range("B3").Value) = tracker Then
            Set SheetWithMatchingB3 = sht
            Exit Function
        End If
        On Error GoTo 0
    Next sht
    Set SheetWithMatchingB3 = Nothing
End Function

Sub TransferNCRDataFromForm()
    Dim fd As FileDialog
    Dim selectedFile As String
    Dim wbSource As Workbook
    Dim wbDest As Workbook
    Dim wsSource As Worksheet
    Dim wsDest As Worksheet
    Dim trackerNumber As String
    Dim targetRow As Long

    On Error GoTo TransferError

    ' Set destination workbook and sheet
    Set wbDest = ThisWorkbook
    Set wsDest = wbDest.Sheets("NCR Log")

    ' Get tracker number from column A of the active row
    targetRow = ActiveCell.Row
    trackerNumber = Trim(wsDest.Cells(targetRow, "A").Value)
    If trackerNumber = "" Then
        MsgBox "No tracker number found in column A of the selected row.", vbExclamation
        Exit Sub
    End If

    ' File picker
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "Select the NCR Form"
    fd.InitialFileName = "Y:\QA\INTERNAL\NCR\Non Conformance Report\NCR 2025\"
    fd.AllowMultiSelect = False

    If fd.Show <> -1 Then
        MsgBox "No file selected. Operation cancelled.", vbExclamation
        Exit Sub
    End If

    selectedFile = fd.SelectedItems(1)
    Set wbSource = Workbooks.Open(selectedFile, ReadOnly:=True)

    ' Find sheet where B3 matches tracker number
    Set wsSource = SheetWithMatchingB3(wbSource, trackerNumber)
    If wsSource Is Nothing Then
        MsgBox "? No sheet found where cell B3 matches tracker number: " & trackerNumber, vbCritical
        wbSource.Close False
        Exit Sub
    End If

    ' Transfer data into the same row in NCR Log
    With wsDest
        .Cells(targetRow, "T").Value = wsSource.Range("F4").Value
        .Cells(targetRow, "K").Value = wsSource.Range("F7").Value
        .Cells(targetRow, "J").Value = wsSource.Range("B7").Value
        .Cells(targetRow, "D").Value = wsSource.Range("G3").Value
        .Cells(targetRow, "B").Value = wsSource.Range("F3").Value
        .Cells(targetRow, "E").Value = wsSource.Range("B4").Value
        .Cells(targetRow, "F").Value = wsSource.Range("B5").Value
        .Cells(targetRow, "G").Value = wsSource.Range("B6").Value
        .Cells(targetRow, "H").Value = wsSource.Range("F6").Value
        .Cells(targetRow, "I").Value = wsSource.Range("F5").Value
        .Cells(targetRow, "L").Value = Left(wsSource.Range("B9").Value, 4)
        .Cells(targetRow, "R").Value = wsSource.Range("A12").Value
        .Cells(targetRow, "M").Value = wsSource.Range("D18").Value
        .Cells(targetRow, "N").Value = wsSource.Range("E18").Value
        .Cells(targetRow, "P").Value = wsSource.Range("G18").Value
        .Cells(targetRow, "S").Value = wsSource.Range("A21").Value
    End With

    wbSource.Close SaveChanges:=False

    MsgBox "? Data transferred from sheet '" & wsSource.Name & "' into row " & targetRow & "!", vbInformation
    Exit Sub

TransferError:
    MsgBox "? Error: " & Err.Description, vbCritical
End Sub




