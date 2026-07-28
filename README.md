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










    Dim wbForm As Workbook, wbKey As Workbook, wbOpen As Workbook
    Dim wsForm As Worksheet, wsKey As Worksheet
    Dim ID As String
    Dim foundRow As Long, lastRow As Long
    Dim i As Long, r As Long
    Dim filePath As Variant
    Dim fName As String
    Dim sh As Worksheet
    Dim msg As String
    Dim catStr As String, catStr2 As String, jobStr As String
    Dim pdfPath As String
    Dim folderPath As String
    Dim exportErr As String
    Dim openedFresh As Boolean
    Dim defaultFolder As String
    Dim invalidChars As Variant, ic As Long

    Set wbKey = ThisWorkbook

    ' --- Get the LOG sheet in THIS workbook ---
    On Error Resume Next
    Set wsKey = wbKey.Sheets("LOG")
    On Error GoTo 0

    If wsKey Is Nothing Then
        msg = "This workbook has no sheet called 'LOG'." & vbNewLine & "Sheets found:" & vbNewLine
        For Each sh In wbKey.Sheets
            msg = msg & "- " & sh.Name & vbNewLine
        Next sh
        MsgBox msg, vbExclamation, "LOG sheet not found"
        Exit Sub
    End If

    ' --- Let the user browse for the source Form file (defaults to the AS1 Claims network folder) ---
    defaultFolder = "Y:\QA\CUSTOMER\CUSTOMER WARRANTY\CUSTOMER WARRANTY FILES 2026\WARRANTY CLAIMS 2026\Wright Bus\AS1 Claims\"

    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "Select the completed Warranty Form file"
        .Filters.Clear
        .Filters.Add "Excel Macro-Enabled Workbook", "*.xlsm"
        .Filters.Add "Excel Workbook", "*.xlsx"
        .Filters.Add "All Excel Files", "*.xls*"
        .Filters.Add "All Files", "*.*"
        .FilterIndex = 3
        .AllowMultiSelect = False
        If Dir(defaultFolder, vbDirectory) <> "" Then
            .InitialFileName = defaultFolder
        End If
        If .Show <> -1 Then
            MsgBox "No file selected. Cancelled.", vbExclamation
            Exit Sub
        End If
        filePath = .SelectedItems(1)
    End With

    ' --- Use the file if it's already open (keeps unsaved changes); otherwise open a fresh copy ---
    fName = Mid(filePath, InStrRev(filePath, "\") + 1)
    Set wbForm = Nothing
    For Each wbOpen In Application.Workbooks
        If wbOpen.Name = fName Then
            Set wbForm = wbOpen
            Exit For
        End If
    Next wbOpen

    openedFresh = False
    If wbForm Is Nothing Then
        Set wbForm = Workbooks.Open(filePath, ReadOnly:=True, UpdateLinks:=0)
        openedFresh = True
    End If

    ' --- Get the FORM sheet in the opened workbook ---
    On Error Resume Next
    Set wsForm = wbForm.Sheets("Form")
    On Error GoTo 0

    If wsForm Is Nothing Then
        msg = "The selected file has no sheet called 'Form'." & vbNewLine & "Sheets found:" & vbNewLine
        For Each sh In wbForm.Sheets
            msg = msg & "- " & sh.Name & vbNewLine
        Next sh
        MsgBox msg, vbExclamation, "Form sheet not found"
        If openedFresh Then wbForm.Close SaveChanges:=False
        Exit Sub
    End If

    ' --- Read the ID from the Form sheet ---
    ID = Trim(CStr(wsForm.Range("C6").Value))   ' GTS URPW No (merged C6:D6)

    If ID = "" Then
        MsgBox "GTS URPW No (cell C6) is blank in the selected file." & vbNewLine & _
               "Please check the file and try again.", vbExclamation, "Missing ID"
        If openedFresh Then wbForm.Close SaveChanges:=False
        Exit Sub
    End If

    ' --- Sanitize ID so it's safe to use as a filename (fixes Run-time error 52) ---
    invalidChars = Array("/", "\", ":", "*", "?", Chr(34), "<", ">", "|")
    For ic = LBound(invalidChars) To UBound(invalidChars)
        ID = Replace(ID, invalidChars(ic), "-")
    Next ic

    ' --- Search column A of LOG for an EXACT match (text-safe comparison) ---
    foundRow = 0
    lastRow = wsKey.Cells(wsKey.Rows.Count, "A").End(xlUp).Row

    For i = 2 To lastRow   ' row 1 = header
        If Trim(CStr(wsKey.Cells(i, "A").Value)) = ID Then
            foundRow = i
            Exit For
        End If
    Next i

    If foundRow = 0 Then
        MsgBox "Warranty code '" & ID & "' was not found in column A of the LOG sheet." & vbNewLine & _
               "No row was added. Please add this code to LOG first, or check for a typo.", _
               vbExclamation, "Code Not Found"
        If openedFresh Then wbForm.Close SaveChanges:=False
        Exit Sub
    End If

    ' --- Concatenate the job-code rows (A39:A47 and B39:B47) ---
    catStr = ""
    jobStr = ""
    For r = 39 To 47
        If Trim(CStr(wsForm.Range("A" & r).Value)) <> "" Then
            If catStr <> "" Then catStr = catStr & ", "
            catStr = catStr & Trim(CStr(wsForm.Range("A" & r).Value))
        End If
        If Trim(CStr(wsForm.Range("B" & r).Value)) <> "" Then
            If jobStr <> "" Then jobStr = jobStr & ", "
            jobStr = jobStr & Trim(CStr(wsForm.Range("B" & r).Value))
        End If
    Next r

    ' --- Concatenate A29:A33 for column W ---
    catStr2 = ""
    For r = 29 To 33
        If Trim(CStr(wsForm.Range("A" & r).Value)) <> "" Then
            If catStr2 <> "" Then catStr2 = catStr2 & ", "
            catStr2 = catStr2 & Trim(CStr(wsForm.Range("A" & r).Value))
        End If
    Next r

    ' --- Match found: transfer data into that exact row ---
    With wsKey
        .Cells(foundRow, "Q").Value = wsForm.Range("C7").Value
        .Cells(foundRow, "U").Value = wsForm.Range("C8").Value
        .Cells(foundRow, "W").Value = catStr2      ' A29:A33 concatenation
        .Cells(foundRow, "R").Value = wsForm.Range("J34").Value
        .Cells(foundRow, "G").Value = catStr        ' A39:A47 concatenation
        .Cells(foundRow, "AL").Value = jobStr
        .Cells(foundRow, "C").Value = wsForm.Range("C9").Value
        .Cells(foundRow, "P").Value = wsForm.Range("H7").Value
        .Cells(foundRow, "O").Value = wsForm.Range("H6").Value
        .Cells(foundRow, "J").Value = wsForm.Range("A20").Value
        .Cells(foundRow, "V").Value = wsForm.Range("H14").Value
        .Cells(foundRow, "T").Value = wsForm.Range("C14").Value
        .Cells(foundRow, "AB").Value = wsForm.Range("K48").Value
        .Cells(foundRow, "AD").Value = wsForm.Range("M34").Value
    End With

    ' --- Set print areas so the PDF captures exactly the right range, one page each ---
    On Error Resume Next
    With wbForm.Sheets("Form").PageSetup
        .PrintArea = "A1:O55"
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .Orientation = xlLandscape
    End With
    With wbForm.Sheets("Evidence").PageSetup
        .PrintArea = "A1:N50"
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .Orientation = xlLandscape
    End With
    On Error GoTo 0

    ' --- Export Form + Evidence sheets as one combined PDF, named by warranty number ---
    folderPath = "Y:\QA\CUSTOMER\CUSTOMER WARRANTY\CUSTOMER WARRANTY FILES 2026\WARRANTY CLAIMS 2026\Wright Bus\AS1 Claims\"
    pdfPath = folderPath & ID & ".pdf"
    exportErr = ""

    If Dir(folderPath, vbDirectory) = "" Then
        exportErr = "Folder not reachable: " & folderPath & vbNewLine & "Check you're connected to the Y: drive."
    Else
        wbForm.Activate

        On Error Resume Next
        Err.Clear
        wbForm.Worksheets(Array("Form", "Evidence")).Select
        If Err.Number <> 0 Then exportErr = "Could not select sheets: " & Err.Description
        On Error GoTo 0

        If exportErr = "" Then
            On Error Resume Next
            Err.Clear
            ActiveWorkbook.ActiveSheet.ExportAsFixedFormat _
                Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard, _
                IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=True
            If Err.Number <> 0 Then exportErr = "Export failed: " & Err.Description
            On Error GoTo 0
        End If

        wsForm.Select
    End If

    If exportErr <> "" Then
        MsgBox "Data was transferred, but the PDF could not be created:" & vbNewLine & exportErr, vbExclamation
    Else
        MsgBox "Warranty code '" & ID & "' found on row " & foundRow & "." & vbNewLine & _
               "Data transferred successfully." & vbNewLine & _
               "PDF saved as: " & pdfPath, vbInformation, "Logged"
    End If

End Sub




