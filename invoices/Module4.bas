Option Explicit

Public Sub GenerateNonGST()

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

        If InStr(1, LCase(wb.name), "vgm invoice system", vbTextCompare) > 0 Then

            Set gstWB = wb
            foundOpen = True
            Exit For

        End If

    Next wb

    If Not foundOpen Then

        MsgBox _
            "Please open the GST workbook before continuing." & vbCrLf & _
            "(Workbook name should contain 'vgm invoice system').", _
            vbExclamation

        Exit Sub

    End If

    '==========================
    'Read GST settings sheet
    '==========================
    On Error Resume Next
    Set gstSettingsWS = gstWB.Worksheets(wsSettings.Range("B9").Value)
    On Error GoTo 0

    If gstSettingsWS Is Nothing Then

        MsgBox _
            "Cannot find sheet '" & wsSettings.Range("B9").Value & _
            "' in " & gstWB.name, _
            vbCritical

        Exit Sub

    End If

    exchangeRate = gstSettingsWS.Range("B2").Value
    
    '==========================
    'Override destination invoice date
    'Settings!B2 -> sheet named in Settings!B9 -> F2
    '==========================
    gstSettingsWS.Range("F2").Value = invoiceDate
    

    'Force Excel to recalculate after changing F2
    Application.Calculate
    
    Do While Application.CalculationState <> xlDone
        DoEvents
    Loop
    
    'Read back the actual value from F2
    gstInvoiceDate = gstSettingsWS.Range("F2").Value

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
    Call ProcessNonGSTInvoices(gstWB, SelectedSheet)


    '==============================
    'Ensure calculations are complete
    '==============================
  '  gstWB.Calculate
    
   ' Do While Application.CalculationState <> xlDone
    '    DoEvents
    'Loop
   
    gstWB.Save
    MsgBox "GST generation completed."
    
    

End Sub
Private Sub ProcessNonGSTInvoices( _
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
            
            '==============================
            'Skip GST clients
            '==============================
            If IsGSTClient(wsClientSetting, clientName) Then
            
                Do While endRow < lastRow
            
                    If Trim(wsData.Cells(endRow + 1, "AH").Value) <> "" Then Exit Do
            
                    If wsData.Cells(endRow + 1, "T").Value <> clientName Then Exit Do
            
                    endRow = endRow + 1
            
                Loop
            
                r = endRow + 1
                GoTo ContinueLoop
            
            End If

            startRow = r

            endRow = r

            Do While endRow < lastRow

                If Trim(wsData.Cells(endRow + 1, "AH").Value) <> "" Then Exit Do

                If wsData.Cells(endRow + 1, "T").Value <> clientName Then Exit Do

                endRow = endRow + 1

            Loop

            '==============================
            'Generate Non template
            '==============================
            FillNonGSTTemplate _
                gstWB, _
                wsMap, _
                wsData, _
                clientName, _
                invoiceRef, _
                startRow, _
                wsClientSetting, _
                endRow
                
            '==============================
            'Export PDF
            '==============================
            ExportInvoicePDF _
                gstWB, _
                wsMap, _
                wsData, _
                clientName, _
                invoiceRef, _
                startRow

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
ContinueLoop:
    Loop

End Sub

Private Sub FillNonGSTTemplate( _
    ByVal gstWB As Workbook, _
    ByVal wsMap As Worksheet, _
    ByVal wsData As Worksheet, _
    ByVal clientName As String, _
    ByVal invoiceRef As String, _
    ByVal startRow As Long, _
    ByVal clientSettingWS As Worksheet, _
    ByVal endRow As Long)

    Dim mapLastRow As Long
    Dim r As Long

    Dim templateSheetName As String
    Dim wsTemplate As Worksheet

    Dim totalCell As Range
    Dim totalRow As Long
    Dim tradeCount As Long

    Dim wsClientSetting As Worksheet
    Dim invoiceSplitType As String
    Dim minAmount As Double
    Dim maxCapAmount As Double
    Dim totalAmount As Double

    Dim foundClient As Boolean
    Dim lastClientRow As Long
    Dim templateStartRow As Long

    Dim gstCell As Range
    Dim totalDueCell As Range

    '========================================
    ' FIND NON-GST TEMPLATE
    '========================================

    foundClient = False
    templateSheetName = ""

    mapLastRow = wsMap.Cells( _
        wsMap.Rows.Count, "A").End(xlUp).Row

    templateStartRow = 0

    For r = 1 To mapLastRow

        If InStr(1, _
            wsMap.Cells(r, "A").Value, _
            "VGM Invoice System", _
            vbTextCompare) > 0 Then

            templateStartRow = r + 1
            Exit For

        End If

    Next r

    If templateStartRow = 0 Then

        MsgBox "Cannot locate the Non-GST template section.", _
               vbCritical
        Exit Sub

    End If

    '========================================
    ' FIND CLIENT TEMPLATE
    '========================================

    For r = templateStartRow To mapLastRow

        If StrComp( _
            Trim(wsMap.Cells(r, "B").Value), _
            Trim(clientName), _
            vbTextCompare) = 0 Then

            foundClient = True
            templateSheetName = Trim( _
                wsMap.Cells(r, "A").Value)

            Exit For

        End If

    Next r

    If templateSheetName = "" Then
        templateSheetName = "Template - Energy"
    End If

    On Error Resume Next
    Set wsTemplate = gstWB.Worksheets(templateSheetName)
    On Error GoTo 0

    If wsTemplate Is Nothing Then Exit Sub

    '========================================
    ' INVOICE NUMBER
    '========================================

    wsTemplate.Range("Q2").Value = invoiceRef

    '========================================
    ' LOCATE TOTAL ROW
    '========================================

    Set totalCell = wsTemplate.Cells.Find( _
        What:="Total", _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    If totalCell Is Nothing Then Exit Sub

    totalRow = totalCell.Row

    '========================================
    ' DELETE OLD TRADE ROWS
    '========================================

    If totalRow > 8 Then
        wsTemplate.Rows("8:" & totalRow - 1).Delete
    End If

    tradeCount = endRow - startRow + 1

    '========================================
    ' COPY NEW TRADE ROWS
    '========================================

    wsData.Range( _
        "A" & startRow & ":S" & endRow).Copy

    wsTemplate.Range("A8").Insert Shift:=xlDown

    Application.CutCopyMode = False

    '========================================
    ' LOCATE TOTAL AGAIN
    '========================================

    Set totalCell = wsTemplate.Cells.Find( _
        What:="Total", _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    '========================================
    ' READ CLIENT SETTING
    '
    ' A = Client Name
    ' D = Minimum Amount
    ' E = Split Type
    ' F = Maximum Cap Amount
    '========================================

    Set wsClientSetting = ThisWorkbook.Worksheets( _
        "Client Setting")

    lastClientRow = wsClientSetting.Cells( _
        wsClientSetting.Rows.Count, "A").End(xlUp).Row

    invoiceSplitType = GetSplitType( _
        wsData.Cells(startRow, "C").Value)

    minAmount = 0
    maxCapAmount = 0

    For r = 2 To lastClientRow

        If StrComp( _
            Trim(wsClientSetting.Cells(r, "A").Value), _
            Trim(clientName), _
            vbTextCompare) = 0 Then

            If UCase(Trim( _
                wsClientSetting.Cells(r, "E").Value)) = _
                invoiceSplitType Then

                ' Minimum amount - Column D
                If IsNumeric( _
                    wsClientSetting.Cells(r, "D").Value) Then

                    minAmount = CDbl( _
                        wsClientSetting.Cells(r, "D").Value)

                End If

                ' Maximum cap - Column F
                If IsNumeric( _
                    wsClientSetting.Cells(r, "F").Value) Then

                    maxCapAmount = CDbl( _
                        wsClientSetting.Cells(r, "F").Value)

                End If

                Exit For

            ElseIf Trim( _
                wsClientSetting.Cells(r, "E").Value) = "" Then

                ' Minimum amount - Column D
                If IsNumeric( _
                    wsClientSetting.Cells(r, "D").Value) Then

                    minAmount = CDbl( _
                        wsClientSetting.Cells(r, "D").Value)

                End If

                ' Maximum cap - Column F
                If IsNumeric( _
                    wsClientSetting.Cells(r, "F").Value) Then

                    maxCapAmount = CDbl( _
                        wsClientSetting.Cells(r, "F").Value)

                End If

                Exit For

            End If

        End If

    Next r

    '========================================
    ' CALCULATE ORIGINAL TOTAL
    '========================================

    totalAmount = Application.WorksheetFunction.Sum( _
        wsData.Range("S" & startRow & ":S" & endRow))

    '========================================
    ' APPLY MINIMUM AND MAXIMUM
    '
    ' RULES:
    '
    ' 1. Apply minimum amount if configured
    ' 2. Apply maximum cap if configured
    ' 3. Blank / 0 cap = No cap
    ' 4. Maximum cap overrides minimum
    '========================================

    If Not totalCell Is Nothing Then

        With totalCell.Offset(0, 4)

            If maxCapAmount > 0 And _
               (totalAmount > maxCapAmount Or _
                minAmount > maxCapAmount) Then

                ' Maximum cap reached
                .Value = maxCapAmount

            ElseIf minAmount > 0 And _
                   totalAmount < minAmount Then

                ' Minimum amount applies
                .Value = minAmount

            Else

                ' Normal sum formula
                .Formula = "=SUM(S8:S" & _
                    (tradeCount + 7) & ")"

            End If

        End With

    End If

    '========================================
    ' TOTAL AMOUNT DUE
    '========================================

    Set gstCell = wsTemplate.Cells.Find( _
        What:="GST", _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    Set totalDueCell = wsTemplate.Cells.Find( _
        What:="Total Amount Due", _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    If Not totalCell Is Nothing _
       And Not gstCell Is Nothing _
       And Not totalDueCell Is Nothing Then

        totalDueCell.Offset(0, 4).Formula = _
            "=" & totalCell.Offset(0, 4).Address( _
                False, False) & _
            "+" & gstCell.Offset(0, 4).Address( _
                False, False)

    End If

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
    Dim splitType As String

    Dim settingsWS As Worksheet

    Dim templatePath As String
    Dim outputFolder As String
    Dim newFile As String

    Dim exportWB As Workbook
    Dim exportWS As Worksheet

    Dim sheetName As String
    Dim rowCount As Long
    

    Dim invoiceSplitType As String

    On Error GoTo ErrorHandler

    Set settingsWS = ThisWorkbook.Worksheets("Settings")
    invoiceSplitType = GetSplitType(CStr(wsData.Cells(startRow, "C").Value))

    '==============================
    'Find client setting
    '==============================
    lastClientRow = clientSettingWS.Cells(clientSettingWS.Rows.Count, "A").End(xlUp).Row

    For r = 2 To lastClientRow
    
        If StrComp(Trim(clientSettingWS.Cells(r, "A").Value), _
                   Trim(clientName), _
                   vbTextCompare) = 0 Then
    
            'Split matches
            If UCase(Trim(clientSettingWS.Cells(r, "E").Value)) = invoiceSplitType Then
    
                exportExcel = (clientSettingWS.Cells(r, "B").Value = True)
                includeLots = InvoiceLotsFlag(clientSettingWS.Cells(r, "H").Value2)
                shortName = Trim(clientSettingWS.Cells(r, "C").Value)
                Exit For
                
            ElseIf Trim(clientSettingWS.Cells(r, "E").Value) = "" Then
                 'Normal client (no split configured)
                exportExcel = (clientSettingWS.Cells(r, "B").Value = True)
                includeLots = InvoiceLotsFlag(clientSettingWS.Cells(r, "H").Value2)
                shortName = Trim(clientSettingWS.Cells(r, "C").Value)
                Exit For

            End If
    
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
    'exportWB.Calculate
    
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

Private Function IsGSTClient(ws As Worksheet, clientName As String) As Boolean

    Dim r As Long
    Dim lastRow As Long

    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    For r = 2 To lastRow

        If StrComp(Trim(ws.Cells(r, "A").Value), _
                   Trim(clientName), _
                   vbTextCompare) = 0 Then

            IsGSTClient = (ws.Cells(r, "D").Value = True)
            Exit Function

        End If

    Next r

End Function
Private Sub ExportInvoicePDF( _
    ByVal gstWB As Workbook, _
    ByVal wsMap As Worksheet, _
    ByVal wsData As Worksheet, _
    ByVal clientName As String, _
    ByVal invoiceRef As String, _
    ByVal startRow As Long)

    Dim outputFolder As String
    Dim pdfFile As String

    Dim wsTemplate As Worksheet
    Dim templateSheetName As String

    Dim lastRow As Long
    Dim r As Long
    
    Dim wsClientSetting As Worksheet
    Dim shortName As String
    
    Dim invoiceSplitType As String

    outputFolder = GetInvoiceOutputFolder()

    If outputFolder = "" Then Exit Sub
    
    '==============================
    'Get client short name
    '==============================
    Set wsClientSetting = ThisWorkbook.Worksheets("Client Setting")
    invoiceSplitType = GetSplitType(wsData.Cells(startRow, "C").Value)
    
    lastRow = wsClientSetting.Cells(wsClientSetting.Rows.Count, "A").End(xlUp).Row
    
    For r = 2 To lastRow
    
        If StrComp(Trim(wsClientSetting.Cells(r, "A").Value), _
                   Trim(clientName), _
                   vbTextCompare) = 0 Then
                   
            'Split matches
            If UCase(Trim(wsClientSetting.Cells(r, "E").Value)) = invoiceSplitType Then
    
                shortName = Trim(wsClientSetting.Cells(r, "C").Value)
                Exit For
                
            ElseIf Trim(wsClientSetting.Cells(r, "E").Value) = "" Then
                 'Normal client (no split configured)
                shortName = Trim(wsClientSetting.Cells(r, "C").Value)
                Exit For

            End If
    
            
            
            'Exit For
    
        End If
    
    Next r

    'Find template
    lastRow = wsMap.Cells(wsMap.Rows.Count, "B").End(xlUp).Row

    For r = 2 To lastRow

        If StrComp(Trim(wsMap.Cells(r, "B").Value), _
                   Trim(clientName), _
                   vbTextCompare) = 0 Then

            templateSheetName = Trim(wsMap.Cells(r, "A").Value)
            Exit For

        End If

    Next r

    If templateSheetName = "" Then
        templateSheetName = "Template - Energy"
    End If
    

    On Error Resume Next
    Set wsTemplate = gstWB.Worksheets(templateSheetName)
    On Error GoTo 0
    
    'Template doesn't exist in this workbook (likely a GST client)
    If wsTemplate Is Nothing Then Exit Sub

    'Only the default template needs the client name updated
    If templateSheetName = "Template - Energy" Then
        wsTemplate.Range("C2").Value = clientName
    End If
    
    If shortName <> "" Then
    
        pdfFile = outputFolder & "\" & _
                  invoiceRef & "_" & shortName & ".pdf"
    
    Else
    
        pdfFile = outputFolder & "\" & _
                  invoiceRef & ".pdf"
    
    End If

    'Already exists
    If Dir(pdfFile) <> "" Then Exit Sub

    wsTemplate.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        fileName:=pdfFile, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False

End Sub

Private Function GetSplitType(ByVal product As String) As String

    product = UCase(product)

    If InStr(product, "BALANCING GROUP") > 0 _
        Or InStr(product, "(BG)") > 0 Then

        GetSplitType = "BG"

    Else
        GetSplitType = "EEX"

    End If

End Function
Public Sub ExportNonGSTTradeOnly(ByVal wsClientSetting As Worksheet, _
    ByVal clientName As String, ByVal invoiceRef As String, _
    ByVal wsData As Worksheet, ByVal startRow As Long, ByVal endRow As Long)

    If IsGSTClient(wsClientSetting, clientName) Then Exit Sub

    GenerateExcelExport wsClientSetting, clientName, invoiceRef, wsData, startRow, endRow

End Sub

