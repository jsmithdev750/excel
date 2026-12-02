Option Explicit

Public Sub GenerateGST()

    Dim wsSettings As Worksheet
    Dim gstWB As Workbook
    Dim invoiceDate As Date
    Dim dataMonth As String

    Dim ws As Worksheet
    Dim SelectedSheet As Worksheet
    Dim wb As Workbook
    Dim foundOpen As Boolean

    Dim gstSettingsWS As Worksheet
    Dim exchangeRate As Variant
    Dim gstInvoiceDate As Variant
    
    Dim targetDate As Date
    Dim monthLong As String
    Dim monthShort As String
    Dim yearLong As String
    Dim yearShort As String
    Dim wsName As String

    Set wsSettings = ThisWorkbook.Worksheets("Settings")

    '==========================
    'Read settings
    '==========================
    If Not IsDate(wsSettings.Range("B2").Value) Then

        MsgBox "Invalid invoice date in Settings!B2.", vbCritical
        Exit Sub

    End If

    invoiceDate = wsSettings.Range("B2").Value

    
    
    
    monthLong = Format(invoiceDate, "MMMM")
    monthShort = Format(invoiceDate, "MMM")
    yearLong = Format(invoiceDate, "yyyy")
    yearShort = Format(invoiceDate, "yy")

    '==========================
    'Check GST workbook is open
    '==========================
    foundOpen = False

    For Each wb In Application.Workbooks

        If InStr(1, LCase(wb.name), "vgm invoice gst", vbTextCompare) > 0 Then

            Set gstWB = wb
            foundOpen = True
            Exit For

        End If

    Next wb

    If Not foundOpen Then

        MsgBox _
            "Please open the GST workbook before continuing." & vbCrLf & _
            "(Workbook name should contain 'VGM Invoice GST').", _
            vbExclamation

        Exit Sub

    End If

    '==========================
    'Read GST settings sheet
    '==========================
    On Error Resume Next
    Set gstSettingsWS = gstWB.Worksheets(wsSettings.Range("B8").Value)
    On Error GoTo 0

    If gstSettingsWS Is Nothing Then

        MsgBox _
            "Cannot find sheet '" & wsSettings.Range("B8").Value & _
            "' in " & gstWB.name, _
            vbCritical

        Exit Sub

    End If

    exchangeRate = gstSettingsWS.Range("B2").Value
    gstInvoiceDate = gstSettingsWS.Range("D2").Value
    
    '==========================
    'Sync invoice date
    '==========================
    If CDate(gstInvoiceDate) <> CDate(invoiceDate) Then
    
        gstSettingsWS.Range("I2").Value = invoiceDate
    
        gstInvoiceDate = invoiceDate
    
    End If

    '==========================
    'User confirmation
    '==========================
    If MsgBox( _
        "Please verify:" & vbCrLf & vbCrLf & _
        "Exchange Rate : " & exchangeRate & vbCrLf & _
        "GST Workbook Invoice Date : " & _
            Format(gstInvoiceDate, "dd MMMM yyyy") & vbCrLf & _
        "Continue?", _
        vbYesNo + vbQuestion) = vbNo Then
    
        Exit Sub
    
    End If
    
    '==========================
    'Checking is folder existed
    '==========================
    Dim outputFolder As String

    outputFolder = GetInvoiceOutputFolder()
    
    If outputFolder = "" Then Exit Sub
    
    MsgBox "Saving location:" & vbCrLf & outputFolder

    '==========================
    'Find matching worksheets
    '==========================
    frmSelectSheet.cboSheets.Clear
    frmSelectSheet.SelectedSheet = ""
    
    Dim matchCount As Long
    
    matchCount = 0
    
    For Each ws In gstWB.Worksheets
    
        wsName = LCase(ws.name)
    
        If _
            InStr(wsName, LCase(monthLong & " " & yearLong)) > 0 _
            Or InStr(wsName, LCase(monthShort & " " & yearLong)) > 0 _
            Or InStr(wsName, LCase(monthLong & " " & yearShort)) > 0 _
            Or InStr(wsName, LCase(monthShort & " " & yearShort)) > 0 Then
    
            matchCount = matchCount + 1
    
            Set SelectedSheet = ws
    
            frmSelectSheet.cboSheets.AddItem ws.name
    
        End If
    
    Next ws
    
    If matchCount = 0 Then
    
    MsgBox _
        "No worksheet found for " & monthLong & " " & yearLong & ".", _
        vbCritical
    
        Exit Sub
    
    End If
    
    'Only one sheet found - use it automatically
    If matchCount = 1 Then
    
        MsgBox "Using worksheet:" & vbCrLf & SelectedSheet.name, vbInformation
    
    Else
    
        'Multiple sheets found - let user choose
        frmSelectSheet.Show
    
        If frmSelectSheet.SelectedSheet = "" Then Exit Sub
    
        Set SelectedSheet = gstWB.Worksheets(frmSelectSheet.SelectedSheet)
    
        MsgBox "Using worksheet:" & vbCrLf & SelectedSheet.name, vbInformation
    
    End If
    
    '===========================================================
    'NEXT STEP
    '
    'SelectedSheet is now the worksheet chosen by the user.
    '===========================================================
    Call ProcessGSTInvoices(gstWB, SelectedSheet)
    
    
    '==============================
    'Ensure calculations are complete
    '==============================
   ' gstWB.Calculate
    
    'Do While Application.CalculationState <> xlDone
     '   DoEvents
    'Loop

    gstWB.Save
    MsgBox "GST generation completed."
    
    

End Sub
Private Sub ProcessGSTInvoices( _
    ByVal gstWB As Workbook, _
    ByVal wsData As Worksheet)

    Dim wsMap As Worksheet
    Dim wsClientSetting As Worksheet
    
    Dim lastRow As Long
    Dim r As Long

    Dim clientName As String
    Dim invoiceRef As String

    Dim startRow As Long
    Dim endRow As Long
    

    Set wsMap = ThisWorkbook.Worksheets("Sheet Name and C2")
    Set wsClientSetting = ThisWorkbook.Worksheets("Client Setting")

    lastRow = wsData.Cells(wsData.Rows.Count, "T").End(xlUp).Row

    r = 2

    Do While r <= lastRow

        If Trim(wsData.Cells(r, "AH").Value) <> "" Then

            invoiceRef = wsData.Cells(r, "AH").Value
            clientName = wsData.Cells(r, "T").Value

            startRow = r

            endRow = r

            Do While endRow < lastRow

                If Trim(wsData.Cells(endRow + 1, "AH").Value) <> "" Then Exit Do

                If wsData.Cells(endRow + 1, "T").Value <> clientName Then Exit Do

                endRow = endRow + 1

            Loop

            '==============================
            'Generate GST template
            '==============================
            FillGSTTemplate _
                gstWB, _
                wsMap, _
                wsData, _
                clientName, _
                invoiceRef, _
                startRow, _
                endRow

            '==============================
            'Generate Excel export if required
            '==============================
            GenerateExcelExport _
                wsClientSetting, _
                clientName, _
                invoiceRef, _
                wsData, _
                startRow, _
                endRow

            r = endRow + 1

        Else

            r = r + 1

        End If

    Loop

End Sub
Private Sub FillGSTTemplate( _
    ByVal gstWB As Workbook, _
    ByVal wsMap As Worksheet, _
    ByVal wsData As Worksheet, _
    ByVal clientName As String, _
    ByVal invoiceRef As String, _
    ByVal startRow As Long, _
    ByVal endRow As Long)

    Dim mapLastRow As Long
    Dim r As Long

    Dim templateSheetName As String
    Dim wsTemplate As Worksheet

    Dim totalCell As Range
    Dim nextTotalCell As Range
    Dim firstTotalAddress As String

    Dim totalRow As Long
    Dim tradeCount As Long

    Dim totalCount As Long
    Dim totalIndex As Long

    Dim mapClient As String
    Dim currentClient As String


    '====================================================
    ' FIND TEMPLATE SHEET + TOTAL COUNT
    '====================================================

    mapLastRow = _
        wsMap.Cells( _
            wsMap.Rows.Count, _
            "B").End(xlUp).Row

    templateSheetName = ""
    totalCount = 1

    currentClient = _
        NormalizeClientName(clientName)


    For r = 2 To mapLastRow

        mapClient = _
            NormalizeClientName( _
                CStr(wsMap.Cells(r, "B").Value))

        If StrComp( _
            mapClient, _
            currentClient, _
            vbTextCompare) = 0 Then

            'Column A = template sheet
            templateSheetName = _
                Trim(CStr( _
                    wsMap.Cells(r, "A").Value))

            'Column C = Total Count
            If IsNumeric( _
                wsMap.Cells(r, "C").Value) Then

                totalCount = _
                    CLng( _
                        wsMap.Cells(r, "C").Value)

                If totalCount < 1 Then
                    totalCount = 1
                End If

            End If

            Exit For

        End If

    Next r


    '====================================================
    ' TEMPLATE MAPPING NOT FOUND
    '====================================================

   If templateSheetName = "" Then

    '    MsgBox _
     '       "Cannot find GST mapping for client:" & _
      '      vbCrLf & vbCrLf & _
       '     clientName, _
        '    vbCritical

        Exit Sub

    End If


    '====================================================
    ' FIND TEMPLATE WORKSHEET
    '====================================================

    Set wsTemplate = Nothing

    On Error Resume Next

    Set wsTemplate = _
        gstWB.Worksheets(templateSheetName)

    On Error GoTo 0


    If wsTemplate Is Nothing Then

        'MsgBox _
         '   "Cannot find GST template sheet:" & _
          '  vbCrLf & vbCrLf & _
           ' templateSheetName, _
            'vbCritical

        Exit Sub

    End If


    '====================================================
    ' INVOICE NUMBER
    '====================================================

    wsTemplate.Range("Q2").Value = invoiceRef


    '====================================================
    ' FIND FIRST / EARLIEST TOTAL BEFORE GST
    '
    ' After bottom-right means Find wraps back to A1,
    ' therefore xlNext returns the earliest matching row.
    '
    ' NO large loops.
    '====================================================

    Set totalCell = Nothing

    Set totalCell = _
        wsTemplate.Cells.Find( _
            What:="Total before GST", _
            After:=wsTemplate.Cells( _
                wsTemplate.Rows.Count, _
                wsTemplate.Columns.Count), _
            LookIn:=xlValues, _
            LookAt:=xlWhole, _
            SearchOrder:=xlByRows, _
            SearchDirection:=xlNext, _
            MatchCase:=False)


    If totalCell Is Nothing Then

        MsgBox _
            "Cannot find 'Total before GST' in:" & _
            vbCrLf & vbCrLf & _
            wsTemplate.name, _
            vbCritical

        Exit Sub

    End If


    totalRow = totalCell.Row


    '====================================================
    ' DELETE OLD TRADE ROWS
    '
    ' Example:
    '
    ' First Total = row 12
    '
    ' Delete rows 8:11
    '
    ' If Balyasny has another Total later,
    ' that second Total is NOT involved here.
    '====================================================

    If totalRow > 8 Then

        wsTemplate.Rows( _
            "8:" & totalRow - 1).Delete

    End If


    '====================================================
    ' NUMBER OF NEW TRADES
    '====================================================

    tradeCount = _
        endRow - startRow + 1


    '====================================================
    ' COPY / INSERT NEW TRADE ROWS
    '====================================================

    wsData.Range( _
        "A" & startRow & _
        ":S" & endRow).Copy

    wsTemplate.Range("A8").Insert _
        Shift:=xlDown

    Application.CutCopyMode = False


    '====================================================
    ' FIND FIRST TOTAL AGAIN
    '
    ' Rows have moved after inserting the new trades.
    '====================================================

    Set totalCell = Nothing

    Set totalCell = _
        wsTemplate.Cells.Find( _
            What:="Total before GST", _
            After:=wsTemplate.Cells( _
                wsTemplate.Rows.Count, _
                wsTemplate.Columns.Count), _
            LookIn:=xlValues, _
            LookAt:=xlWhole, _
            SearchOrder:=xlByRows, _
            SearchDirection:=xlNext, _
            MatchCase:=False)


    If totalCell Is Nothing Then

        MsgBox _
            "Cannot find 'Total before GST' after inserting trades." & _
            vbCrLf & vbCrLf & _
            wsTemplate.name, _
            vbCritical

        Exit Sub

    End If


    firstTotalAddress = _
        totalCell.Address


    '====================================================
    ' UPDATE TOTAL FORMULAS
    '
    ' Total Count = 1
    '   first Total only
    '
    ' Total Count = 2
    '   first Total + next Total
    '====================================================

    For totalIndex = 1 To totalCount

        '4 columns right of "Total before GST"
        totalCell.Offset(0, 4).Formula = _
            "=SUM(S8:S" & _
            (tradeCount + 7) & _
            ")"


        '================================================
        ' FIND NEXT TOTAL IF REQUIRED
        '================================================

        If totalIndex < totalCount Then

            Set nextTotalCell = _
                wsTemplate.Cells.Find( _
                    What:="Total before GST", _
                    After:=totalCell, _
                    LookIn:=xlValues, _
                    LookAt:=xlWhole, _
                    SearchOrder:=xlByRows, _
                    SearchDirection:=xlNext, _
                    MatchCase:=False)


            If nextTotalCell Is Nothing Then

                MsgBox _
                    "Expected " & totalCount & _
                    " 'Total before GST' rows for:" & _
                    vbCrLf & vbCrLf & _
                    clientName & _
                    vbCrLf & vbCrLf & _
                    "But another Total could not be found.", _
                    vbExclamation

                Exit For

            End If


            'If Find wrapped back to the first Total,
            'there is actually no second Total.
            If nextTotalCell.Address = _
                firstTotalAddress Then

                MsgBox _
                    "Expected " & totalCount & _
                    " 'Total before GST' rows for:" & _
                    vbCrLf & vbCrLf & _
                    clientName & _
                    vbCrLf & vbCrLf & _
                    "Only one Total was found.", _
                    vbExclamation

                Exit For

            End If


            Set totalCell = nextTotalCell

        End If

    Next totalIndex

End Sub
Private Function GetInvoiceOutputFolder() As String

    Dim wsSettings As Worksheet
    Dim basePath As String
    
    Dim invoiceDate As Date
    Dim yearFolder As String
    Dim monthFolder As String
    
    Dim yearPath As String
    Dim monthPath As String
    
    Dim fso As Object
    
    Set wsSettings = ThisWorkbook.Worksheets("Settings")
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    '==============================
    'Read settings
    '==============================
    basePath = "C:\Users\" & wsSettings.Range("A5").Value & "\" & _
               Trim(wsSettings.Range("A16").Value)
    
    If basePath = "" Then
        MsgBox "Output folder path missing in Settings!A16"
        Exit Function
    End If
    
    
    If Not IsDate(wsSettings.Range("B2").Value) Then
        MsgBox "Invalid invoice date"
        Exit Function
    End If
    
    invoiceDate = wsSettings.Range("B2").Value
    
    
    '==============================
    'Folder names
    '==============================
    yearFolder = Format(invoiceDate, "yyyy")
    
    monthFolder = Format(invoiceDate, "yyyymm") & " " & _
                  Format(invoiceDate, "mmm")
    
    
    '==============================
    'Year folder
    '==============================
    yearPath = fso.BuildPath(basePath, yearFolder)
    
    If Not fso.FolderExists(yearPath) Then
        
        fso.CreateFolder yearPath
        
    End If
    
    
    '==============================
    'Month folder
    '==============================
    monthPath = fso.BuildPath(yearPath, monthFolder)
    
    If Not fso.FolderExists(monthPath) Then
        
        fso.CreateFolder monthPath
        
    End If
    
    
    GetInvoiceOutputFolder = monthPath


End Function
Private Sub GenerateExcelExport( _
    ByVal clientSettingWS As Worksheet, _
    ByVal clientName As String, _
    ByVal invoiceRef As String, _
    ByVal wsData As Worksheet, _
    ByVal startRow As Long, _
    ByVal endRow As Long)

    Dim r As Long
    Dim lastClientRow As Long

    Dim includeLots As Boolean
    Dim lotValues As Variant
    Dim createdLotsFile As Boolean
    Dim savedLotsFile As Boolean
    Dim lotsErrNumber As Long
    Dim lotsErrText As String
    Dim exportExcel As Boolean
    Dim shortName As String

    Dim settingsWS As Worksheet

    Dim templatePath As String
    Dim outputFolder As String
    Dim newFile As String

    Dim exportWB As Workbook
    Dim exportWS As Worksheet

    Dim sheetName As String
    Dim rowCount As Long

    On Error GoTo ErrorHandler

    Set settingsWS = ThisWorkbook.Worksheets("Settings")

    '==============================
    'Find client setting
    '==============================
    lastClientRow = clientSettingWS.Cells(clientSettingWS.Rows.Count, "A").End(xlUp).Row

    For r = 2 To lastClientRow

        If StrComp(Trim(clientSettingWS.Cells(r, "A").Value), _
                   Trim(clientName), _
                   vbTextCompare) = 0 Then

            exportExcel = (clientSettingWS.Cells(r, "B").Value = True)
                includeLots = InvoiceLotsFlag(clientSettingWS.Cells(r, "H").Value2)
            shortName = Trim(clientSettingWS.Cells(r, "C").Value)

            Exit For

        End If

    Next r

    '==============================
    'No export required
    '==============================
    If exportExcel = False Then Exit Sub

    '==============================
    'Get save folder
    '==============================
    outputFolder = GetInvoiceOutputFolder()

    If outputFolder = "" Then Exit Sub

    '==============================
    'Template path
    '==============================
    templatePath = "C:\Users\" & _
                   Trim(settingsWS.Range("A5").Value) & "\" & _
                   Trim(settingsWS.Range("A13").Value)

    If Dir(templatePath) = "" Then
        Err.Raise vbObjectError + 1000, , _
            "Excel template not found:" & vbCrLf & templatePath
    End If

    '==============================
    'Build filename
    '==============================
    If shortName <> "" Then

        newFile = outputFolder & "\" & _
                  invoiceRef & "_" & shortName & ".xlsx"

    Else

        newFile = outputFolder & "\" & _
                  invoiceRef & ".xlsx"

    End If

    '==============================
    'Skip if already exists
    '==============================
    If Dir(newFile) <> "" Then Exit Sub

    '==============================
    'Copy template
    '==============================
    If includeLots Then lotValues = GetInvoiceLotValues(wsData, startRow, endRow)
    FileCopy templatePath, newFile
    createdLotsFile = includeLots

    '==============================
    'Open copied workbook
    '==============================
    Set exportWB = Workbooks.Open(newFile)

    Set exportWS = exportWB.Worksheets(1)

    '==============================
    'Rename sheet
    '==============================
    sheetName = Format(settingsWS.Range("B2").Value, "mmmm yyyy")

    On Error Resume Next
    exportWS.name = sheetName
    Err.Clear
    On Error GoTo ErrorHandler

    '==============================
    'Clear template
    '==============================
    exportWS.Rows("2:" & exportWS.Rows.Count).ClearContents

    '==============================
    'Paste values
    '==============================
    rowCount = endRow - startRow + 1

    exportWS.Range("A2:S" & rowCount + 1).Value = _
        wsData.Range("A" & startRow & ":S" & endRow).Value

    If includeLots Then AppendInvoiceLots exportWS, lotValues, 20
    
    '==============================
    'Ensure calculations are complete
    '==============================
   ' exportWB.Calculate
    
    'Do While Application.CalculationState <> xlDone
     '   DoEvents
    'Loop
    
    '==============================
    'Save
    '==============================
    exportWB.Save
    savedLotsFile = includeLots
    exportWB.Close SaveChanges:=False
    Set exportWB = Nothing
    
CleanExit:

    On Error Resume Next

    If Not exportWB Is Nothing Then
        exportWB.Close SaveChanges:=False
        Set exportWB = Nothing
    End If

    Exit Sub

ErrorHandler:

    lotsErrNumber = Err.Number
    lotsErrText = Err.description
    On Error Resume Next

    If Not exportWB Is Nothing Then
        exportWB.Close SaveChanges:=False
        Set exportWB = Nothing
    End If

    If createdLotsFile And Not savedLotsFile Then Kill newFile

    MsgBox _
        "GenerateExcelExport failed." & vbCrLf & vbCrLf & _
        "Client : " & clientName & vbCrLf & _
        "Invoice : " & invoiceRef & vbCrLf & vbCrLf & _
        "Error " & lotsErrNumber & vbCrLf & _
        lotsErrText, _
        vbCritical

    Resume CleanExit

End Sub


Private Function NormalizeClientName( _
    ByVal text As String) As String

    'Replace hidden non-breaking spaces
    text = Replace(text, ChrW(160), " ")

    'Remove tabs
    text = Replace(text, vbTab, " ")

    'Trim outside spaces
    text = Trim(text)

    'Collapse double spaces
    Do While InStr(text, "  ") > 0

        text = Replace(text, "  ", " ")

    Loop

    NormalizeClientName = text

End Function
Public Sub ExportGSTTradeOnly(ByVal wsClientSetting As Worksheet, _
    ByVal clientName As String, ByVal invoiceRef As String, _
    ByVal wsData As Worksheet, ByVal startRow As Long, ByVal endRow As Long)

    GenerateExcelExport wsClientSetting, clientName, invoiceRef, wsData, startRow, endRow

End Sub

