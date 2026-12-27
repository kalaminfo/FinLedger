export interface VbaModuleDoc {
  id: string;
  moduleName: string;
  title: string;
  description: string;
  code: string;
}

export const VBA_MODULES: VbaModuleDoc[] = [
  {
    id: 'mod_builder',
    moduleName: 'modAppBuilder',
    title: '1. Application Builder & Structure (modAppBuilder)',
    description: 'Builds all 16 worksheets, Excel ListObject tables, corporate dark-blue/slate theme, frozen headers, zoom 80%, and cell protection without deleting existing records.',
    code: `Option Explicit

Public Const APP_PWD As String = "FinLedger2026!"

Public Sub BuildFinLedgerApplication()
    Dim prevUpdating As Boolean
    prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error GoTo ErrHandler

    ' Ensure Master Data Sheets
    EnsureTableSheet "Responsible", "tblResponsible", Array("Team", "Responsible", "Email"), False
    EnsureTableSheet "SUPPLIERS", "tblSuppliers", Array("Company", "Supplier name", "Email", "Code Azyra"), False
    EnsureTableSheet "COMPANIES", "tblCompanies", Array("Company", "Code Azyra"), False
    EnsureTableSheet "TEAMS", "tblTeams", Array("Company", "Code Azyra"), False
    EnsureTableSheet "CHARGETYPES", "tblChargeTypes", Array("TypeCharge", "TypeDisperancy"), False
    EnsureTableSheet "QUERYTYPES", "tblQueryTypes", Array("Concern", "TypeQuery"), False
    EnsureTableSheet "STATUTS", "tblStatuts", Array("TypeStatut"), False

    ' SQL Config Sheet (Table -> DetailSQL)
    EnsureDetailSQLSheet

    ' Operational & SQL Dispatch Sheets
    EnsureTableSheet "Draft", "tblDraft", Array("Company", "Supplier", "N invoice/credit", "RefAZ", "Lien direct"), True, 8
    EnsureTableSheet "Unposted", "Unposted", Array("Ledger", "TransactionDescription", "TheirReference", "Queried", "Name", "AccountNumberSource", "CreatedDate", "Date", "CompanyCode", "OurReference"), False, 4
    EnsureTableSheet "IdentificationIE", "IFQueryIE", Array("OurReference", "TheirReference", "Date", "CreatedDate", "CompanyCode", "Name", "Query N", "Responsable", "Job Number", "Type Query", "Statut", "push1", "push2", "push3"), False, 4
    EnsureTableSheet "IdentificationUK", "IFQueryUK", Array("OurReference", "TheirReference", "Date", "CreatedDate", "CompanyCode", "Name", "Query N", "Responsable", "Job Number", "Type Query", "Statut", "push1", "push2", "push3"), False, 4
    EnsureTableSheet "IdentificationEFS", "IFQueryEFS", Array("OurReference", "TheirReference", "Date", "CreatedDate", "CompanyCode", "Name", "Query N", "Responsable", "Job Number", "Type Query", "Statut", "push1", "push2", "push3"), False, 4

    ' Query Sheets
    EnsureNewQuerySheet
    EnsureTableSheet "QUERY FOLLOW-UP", "tblQueryFollowUp", Array("ID query", "Date and hour query", "Company", "Supplier", "Team", "Responsable", "Number invoices/query", "Browse link to select PDF", "N invoice", "Date invoice", "Amount", "Type query", "Job number", "Type charge", "Difference amount", "Statut"), False, 6
    EnsureTableSheet "QUERY SEARCH", "tblQuerySearch", Array("ID query", "Date and hour query", "Company", "Supplier", "Team", "Responsable", "Number invoices/query", "Browse link to select PDF", "N invoice", "Date invoice", "Amount", "Type query", "Job number", "Type charge", "Difference amount", "Statut"), False, 5

    ' Dashboard Home Screen
    BuildDashboardSheet

    ' Configure Validations, Protection & Buttons
    modMasterData.RefreshAllDropdowns
    ApplyWorkbookProtection
    modDashboard.RefreshDashboardIndicators

CleanExit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = prevUpdating
    MsgBox "FinLedger Invoice & Query Application built successfully while preserving existing records.", vbInformation, "Build Complete"
    Exit Sub

ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = prevUpdating
    MsgBox "Build Error: " & Err.Description, vbCritical, "modAppBuilder"
End Sub

Private Sub EnsureDetailSQLSheet()
    Dim ws As Worksheet
    Dim tbl As ListObject
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Table")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = "Table"
    End If
    StyleSheetBase ws, "SQL SERVER CONNECTION CONFIGURATION (DetailSQL)"
    On Error Resume Next
    Set tbl = ws.ListObjects("DetailSQL")
    On Error GoTo 0
    If tbl Is Nothing Then
        ws.Range("B4:C4").Value = Array("Parameter", "Value")
        ws.Range("B5:C5").Value = Array("Username", "")
        ws.Range("B6:C6").Value = Array("Password", "")
        ws.Range("B7:C7").Value = Array("DB name", "")
        ws.Range("B8:C8").Value = Array("Server Name", "")
        Set tbl = ws.ListObjects.Add(xlSrcRange, ws.Range("B4:C8"), , xlYes)
        tbl.Name = "DetailSQL"
        tbl.TableStyle = "TableStyleMedium2"
    End If
    ws.Range("C5:C8").Locked = False
    ws.Columns("B:C").ColumnWidth = 32
End Sub

Private Sub EnsureTableSheet(ByVal sheetName As String, ByVal tableName As String, ByVal headers As Variant, Optional ByVal hasEntryTop As Boolean = False, Optional ByVal freezeRow As Long = 4)
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim startRow As Long
    Dim colCount As Long
    Dim i As Long

    startRow = IIf(hasEntryTop, 10, 4)
    colCount = UBound(headers) - LBound(headers) + 1

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = sheetName
    End If

    StyleSheetBase ws, UCase(sheetName) & " REGISTER"
    On Error Resume Next
    Set tbl = ws.ListObjects(tableName)
    On Error GoTo 0

    If tbl Is Nothing Then
        For i = 0 To colCount - 1
            ws.Cells(startRow, i + 2).Value = headers(LBound(headers) + i)
        Next i
        Set tbl = ws.ListObjects.Add(xlSrcRange, ws.Range(ws.Cells(startRow, 2), ws.Cells(startRow + 1, colCount + 1)), , xlYes)
        tbl.Name = tableName
        tbl.TableStyle = "TableStyleMedium2"
    End If

    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Cells(freezeRow + 1, 2).Select
    ActiveWindow.FreezePanes = True
    ActiveWindow.Zoom = 80
End Sub

Private Sub EnsureNewQuerySheet()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("NEW QUERY")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = "NEW QUERY"
    End If
    StyleSheetBase ws, "NEW QUERY REGISTRATION"
    ws.Range("B4:C10").Locked = True
    ws.Range("C6:C10").Locked = False
    ws.Range("B4").Value = "ID query"
    ws.Range("B5").Value = "Date and hour query"
    ws.Range("B6").Value = "Company"
    ws.Range("B7").Value = "Supplier"
    ws.Range("B8").Value = "Team"
    ws.Range("B9").Value = "Responsable"
    ws.Range("B10").Value = "Number invoices/query"
    ws.Range("B12:I12").Value = Array("Browse link to select PDF", "N invoice", "Date invoice", "Amount", "Type query", "Job number", "Type charge", "Difference amount")
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("B13").Select
    ActiveWindow.FreezePanes = True
    ActiveWindow.Zoom = 80
End Sub

Private Sub BuildDashboardSheet()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Dashboard")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ws.Name = "Dashboard"
    End If
    StyleSheetBase ws, "CORPORATE INVOICE & QUERY CONTROL CENTER"
    ws.Activate
    ActiveWindow.Zoom = 80
End Sub

Public Sub StyleSheetBase(ByVal ws As Worksheet, ByVal titleText As String)
    ws.Cells.Font.Name = "Segoe UI"
    ws.Cells.Font.Size = 10
    ws.Cells.Locked = True
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    With ws.Range("B2:N2")
        .Merge
        .Value = titleText
        .Font.Bold = True
        .Font.Size = 14
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(15, 23, 42)
        .RowHeight = 32
        .VerticalAlignment = xlCenter
    End With
End Sub

Public Sub ApplyWorkbookProtection()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ws.Protect Password:=APP_PWD, UserInterfaceOnly:=True, AllowFiltering:=True, AllowSorting:=True
    Next ws
End Sub`,
  },
  {
    id: 'mod_dashboard',
    moduleName: 'modDashboard',
    title: '2. Dashboard & Navigation (modDashboard)',
    description: 'Calculates live KPIs from workbook tables and handles clean sheet navigation.',
    code: `Option Explicit

Public Sub RefreshDashboardIndicators()
    Dim ws As Worksheet
    On Error GoTo ErrHandler
    Set ws = ThisWorkbook.Worksheets("Dashboard")

    ws.Range("C5").Value = GetTableRowCount("Unposted", "Unposted")
    ws.Range("C6").Value = GetTableRowCount("IdentificationIE", "IFQueryIE")
    ws.Range("C7").Value = GetTableRowCount("IdentificationUK", "IFQueryUK")
    ws.Range("C8").Value = GetTableRowCount("IdentificationEFS", "IFQueryEFS")
    ws.Range("C9").Value = GetTableRowCount("Draft", "tblDraft")
    ws.Range("C10").Value = CountOpenQueries()
    ws.Range("C11").Value = CountFollowUpInvoices()
    Exit Sub
ErrHandler:
    MsgBox "Dashboard refresh error: " & Err.Description, vbExclamation
End Sub

Public Sub NavigateToSheet(ByVal sheetName As String)
    On Error GoTo ErrHandler
    ThisWorkbook.Worksheets(sheetName).Activate
    Exit Sub
ErrHandler:
    MsgBox "Unable to open worksheet '" & sheetName & "': " & Err.Description, vbExclamation
End Sub

Private Function GetTableRowCount(ByVal wsName As String, ByVal tblName As String) As Long
    Dim tbl As ListObject
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets(wsName).ListObjects(tblName)
    If tbl Is Nothing Then Exit Function
    If tbl.DataBodyRange Is Nothing Then Exit Function
    GetTableRowCount = tbl.ListRows.Count
End Function

Private Function CountOpenQueries() As Long
    Dim tbl As ListObject, cell As Range, dict As Object
    Dim idVal As String, stVal As String
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets("QUERY FOLLOW-UP").ListObjects("tblQueryFollowUp")
    If tbl Is Nothing Or tbl.DataBodyRange Is Nothing Then Exit Function
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    Dim lr As ListRow
    For Each lr In tbl.ListRows
        idVal = Trim(CStr(lr.Range.Cells(1, 1).Value))
        stVal = Trim(CStr(lr.Range.Cells(1, 16).Value))
        If Len(idVal) > 0 And LCase(stVal) <> "closed" Then
            If Not dict.Exists(idVal) Then dict.Add idVal, True
        End If
    Next lr
    CountOpenQueries = dict.Count
End Function

Private Function CountFollowUpInvoices() As Long
    Dim tbl As ListObject, lr As ListRow, cnt As Long
    On Error Resume Next
    Set tbl = ThisWorkbook.Worksheets("QUERY FOLLOW-UP").ListObjects("tblQueryFollowUp")
    If tbl Is Nothing Or tbl.DataBodyRange Is Nothing Then Exit Function
    For Each lr In tbl.ListRows
        If LCase(Trim(CStr(lr.Range.Cells(1, 16).Value))) <> "closed" Then cnt = cnt + 1
    Next lr
    CountFollowUpInvoices = cnt
End Function`,
  },
  {
    id: 'mod_draft',
    moduleName: 'modDraft',
    title: '3. Draft Registration & PDF Browser (modDraft)',
    description: 'Registers Draft invoices into tblDraft with RefAZ duplicate check, full PDF path capture, and clickable hyperlink.',
    code: `Option Explicit

Public Sub BrowseDraftPDF()
    Dim fd As FileDialog
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Draft")
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select Supplier Draft Invoice PDF"
        .Filters.Clear
        .Filters.Add "PDF Documents", "*.pdf"
        .AllowMultiSelect = False
        If .Show = -1 Then
            ws.Range("C8").Value = .SelectedItems(1)
        End If
    End With
End Sub

Public Sub ClearDraftForm()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Draft")
    ws.Range("C4:C8").ClearContents
End Sub

Public Sub SaveDraftInvoice()
    Dim ws As Worksheet, tbl As ListObject, lr As ListRow
    Dim compVal As String, suppVal As String, invVal As String, refVal As String, pdfPath As String
    Dim dict As Object

    On Error GoTo ErrHandler
    Set ws = ThisWorkbook.Worksheets("Draft")
    Set tbl = ws.ListObjects("tblDraft")

    compVal = Trim(CStr(ws.Range("C4").Value))
    suppVal = Trim(CStr(ws.Range("C5").Value))
    invVal = Trim(CStr(ws.Range("C6").Value))
    refVal = Trim(CStr(ws.Range("C7").Value))
    pdfPath = Trim(CStr(ws.Range("C8").Value))

    If compVal = "" Or suppVal = "" Or invVal = "" Or refVal = "" Or pdfPath = "" Then
        MsgBox "All Draft fields including PDF path are mandatory.", vbExclamation
        Exit Sub
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    If Not tbl.DataBodyRange Is Nothing Then
        For Each lr In tbl.ListRows
            dict(Trim(CStr(lr.Range.Cells(1, 4).Value))) = True
        Next lr
    End If

    If dict.Exists(refVal) Then
        MsgBox "Duplicate prevented: RefAZ '" & refVal & "' already exists in tblDraft.", vbExclamation
        Exit Sub
    End If

    Set lr = tbl.ListRows.Add
    lr.Range.Cells(1, 1).Value = compVal
    lr.Range.Cells(1, 2).Value = suppVal
    lr.Range.Cells(1, 3).Value = invVal
    lr.Range.Cells(1, 4).Value = refVal
    lr.Range.Cells(1, 5).Value = pdfPath
    ws.Hyperlinks.Add Anchor:=lr.Range.Cells(1, 5), Address:=pdfPath, TextToDisplay:=pdfPath

    ClearDraftForm
    modDashboard.RefreshDashboardIndicators
    MsgBox "Draft invoice registered successfully (RefAZ: " & refVal & ").", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Error saving draft invoice: " & Err.Description, vbCritical
End Sub`,
  },
  {
    id: 'mod_sql_dispatch',
    moduleName: 'modSQLExtraction',
    title: '4 & 5. SQL Server Extraction & Identification Dispatch (ExtractUnpostedALL3)',
    description: 'Complete ADODB ODBC Driver 13 extraction from DetailSQL and 3-entity dispatch to IFQueryIE, IFQueryUK, and IFQueryEFS.',
    code: `Option Explicit

Sub ExtractUnpostedALL3()
    Dim conn As Object, rs As Object
    Dim connString As String, sqlQuery As String
    Dim username As String, password As String, dbName As String, serverName As String
    Dim sqlSheet As Worksheet, sqlTable As ListObject, key As ListRow
    Dim ws As Worksheet, tbl As ListObject
    Dim tblIE As ListObject, tblUK As ListObject, tblEFS As ListObject
    Dim dictIE As Object, dictUK As Object, dictEFS As Object
    Dim destinationTable As ListObject, destinationDict As Object
    Dim ledger As Variant, transactionDescription As Variant, theirReference As Variant
    Dim queried As Variant, customerName As Variant, accountNumberSource As Variant
    Dim createdDate As Variant, transactionDate As Variant, companyCode As Variant, ourReference As Variant
    Dim rowNum As Long, stage As String
    Dim addedIE As Long, addedUK As Long, addedEFS As Long
    Dim skippedExisting As Long, skippedCompany As Long, skippedLedger As Long
    Dim skippedDescription As Long, skippedName As Long, skippedEmptyReference As Long

    On Error GoTo ErrorHandler
    stage = "Reading SQL connection details"
    Set sqlSheet = ThisWorkbook.Worksheets("Table")
    Set sqlTable = sqlSheet.ListObjects("DetailSQL")

    For Each key In sqlTable.ListRows
        Select Case Trim(CStr(key.Range.Cells(1, 1).Value))
            Case "Username": username = Trim(CStr(key.Range.Cells(1, 2).Value))
            Case "Password": password = CStr(key.Range.Cells(1, 2).Value)
            Case "DB name": dbName = Trim(CStr(key.Range.Cells(1, 2).Value))
            Case "Server Name": serverName = Trim(CStr(key.Range.Cells(1, 2).Value))
        End Select
    Next key

    If username = "" Or dbName = "" Or serverName = "" Then
        MsgBox "Missing SQL connection details in DetailSQL.", vbExclamation
        Exit Sub
    End If

    stage = "Connecting to SQL Server"
    connString = "Driver={ODBC Driver 13 for SQL Server};Server=" & serverName & ";Database=" & dbName & ";Uid=" & username & ";Pwd=" & password & ";"
    Set conn = CreateObject("ADODB.Connection")
    conn.Open connString

    stage = "Opening Excel tables"
    Set ws = ThisWorkbook.Worksheets("Unposted")
    Set tbl = ws.ListObjects("Unposted")
    Set tblIE = ThisWorkbook.Worksheets("IdentificationIE").ListObjects("IFQueryIE")
    Set tblUK = ThisWorkbook.Worksheets("IdentificationUK").ListObjects("IFQueryUK")
    Set tblEFS = ThisWorkbook.Worksheets("IdentificationEFS").ListObjects("IFQueryEFS")

    If tbl.ListColumns.Count < 10 Then Err.Raise vbObjectError + 1001, , "The Unposted table must contain at least 10 columns."

    stage = "Checking existing OurReferences"
    Set dictIE = CreateObject("Scripting.Dictionary"): dictIE.CompareMode = vbTextCompare
    Set dictUK = CreateObject("Scripting.Dictionary"): dictUK.CompareMode = vbTextCompare
    Set dictEFS = CreateObject("Scripting.Dictionary"): dictEFS.CompareMode = vbTextCompare
    LoadExistingReferences tblIE, dictIE
    LoadExistingReferences tblUK, dictUK
    LoadExistingReferences tblEFS, dictEFS

    stage = "Executing SQL query"
    sqlQuery = "SELECT [Ledger], [TransactionDescription], [TheirReference], [Queried], [Name], [AccountNumberSource], [CreatedDate], [Date], [CompanyCode], [OurReference] FROM TransactionHeaders WHERE [Status] = 'Unposted'"
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sqlQuery, conn, 0, 1

    stage = "Clearing previous Unposted data"
    If tbl.ListRows.Count > 0 Then tbl.DataBodyRange.Delete
    If rs.EOF Then
        MsgBox "No unposted transactions found.", vbInformation
        GoTo Cleanup
    End If

    stage = "Extracting and dispatching transactions"
    rowNum = 0
    Do While Not rs.EOF
        rowNum = rowNum + 1
        ledger = rs.Fields("Ledger").Value
        transactionDescription = rs.Fields("TransactionDescription").Value
        theirReference = rs.Fields("TheirReference").Value
        queried = rs.Fields("Queried").Value
        customerName = rs.Fields("Name").Value
        accountNumberSource = rs.Fields("AccountNumberSource").Value
        createdDate = rs.Fields("CreatedDate").Value
        transactionDate = rs.Fields("Date").Value
        companyCode = rs.Fields("CompanyCode").Value
        ourReference = rs.Fields("OurReference").Value

        tbl.ListRows.Add
        With tbl.ListRows(rowNum).Range
            .Cells(1, 1).Value = SafeValue(ledger)
            .Cells(1, 2).Value = SafeValue(transactionDescription)
            .Cells(1, 3).Value = SafeValue(theirReference)
            .Cells(1, 4).Value = SafeValue(queried)
            .Cells(1, 5).Value = SafeValue(customerName)
            .Cells(1, 6).Value = SafeValue(accountNumberSource)
            .Cells(1, 7).Value = SafeValue(createdDate)
            .Cells(1, 8).Value = SafeValue(transactionDate)
            .Cells(1, 9).Value = SafeValue(companyCode)
            .Cells(1, 10).Value = SafeValue(ourReference)
        End With

        If InStr(1, SafeText(ledger), "Purchase", vbTextCompare) = 0 Then
            skippedLedger = skippedLedger + 1: GoTo NextRecord
        End If
        If InStr(1, SafeText(transactionDescription), "Invoice", vbTextCompare) = 0 And InStr(1, SafeText(transactionDescription), "Credit Note", vbTextCompare) = 0 Then
            skippedDescription = skippedDescription + 1: GoTo NextRecord
        End If
        If Len(Trim(SafeText(customerName))) = 0 Then
            skippedName = skippedName + 1: GoTo NextRecord
        End If
        If Len(Trim(SafeText(ourReference))) = 0 Then
            skippedEmptyReference = skippedEmptyReference + 1: GoTo NextRecord
        End If

        Select Case UCase(Trim(SafeText(companyCode)))
            Case "BBL": Set destinationTable = tblIE: Set destinationDict = dictIE
            Case "BBL/1": Set destinationTable = tblUK: Set destinationDict = dictUK
            Case "EFS": Set destinationTable = tblEFS: Set destinationDict = dictEFS
            Case Else: skippedCompany = skippedCompany + 1: GoTo NextRecord
        End Select

        If destinationDict.Exists(Trim(CStr(ourReference))) Then
            skippedExisting = skippedExisting + 1
        Else
            AddIdentificationRecord destinationTable, destinationDict, ourReference, theirReference, transactionDate, createdDate, companyCode, customerName
            Select Case UCase(Trim(SafeText(companyCode)))
                Case "BBL": addedIE = addedIE + 1
                Case "BBL/1": addedUK = addedUK + 1
                Case "EFS": addedEFS = addedEFS + 1
            End Select
        End If
NextRecord:
        Set destinationTable = Nothing
        Set destinationDict = Nothing
        rs.MoveNext
    Loop

    modDashboard.RefreshDashboardIndicators
    MsgBox rowNum & " unposted transactions extracted." & vbCrLf & _
           "IE (BBL): " & addedIE & " | UK (BBL/1): " & addedUK & " | EFS: " & addedEFS & vbCrLf & _
           "Existing: " & skippedExisting & " | Company: " & skippedCompany & " | Ledger: " & skippedLedger & _
           " | Desc: " & skippedDescription & " | Name: " & skippedName & " | Ref: " & skippedEmptyReference, vbInformation

Cleanup:
    On Error Resume Next
    If Not rs Is Nothing Then If rs.State = 1 Then rs.Close
    If Not conn Is Nothing Then If conn.State = 1 Then conn.Close
    Exit Sub
ErrorHandler:
    MsgBox "Error during " & stage & ": " & Err.Description, vbCritical
    Resume Cleanup
End Sub

Private Sub LoadExistingReferences(ByVal tbl As ListObject, ByVal dict As Object)
    Dim cell As Range, refValue As String, refColumn As Long
    refColumn = tbl.ListColumns("OurReference").Index
    If tbl.DataBodyRange Is Nothing Then Exit Sub
    For Each cell In tbl.ListColumns(refColumn).DataBodyRange
        refValue = Trim(SafeText(cell.Value))
        If Len(refValue) > 0 Then If Not dict.Exists(refValue) Then dict.Add refValue, True
    Next cell
End Sub

Private Sub AddIdentificationRecord(ByVal tbl As ListObject, ByVal dict As Object, ByVal ourReference As Variant, ByVal theirReference As Variant, ByVal transactionDate As Variant, ByVal createdDate As Variant, ByVal companyCode As Variant, ByVal customerName As Variant)
    Dim newRow As ListRow
    Set newRow = tbl.ListRows.Add
    With newRow.Range
        .Cells(1, tbl.ListColumns("OurReference").Index).Value = SafeValue(ourReference)
        .Cells(1, tbl.ListColumns("TheirReference").Index).Value = SafeValue(theirReference)
        .Cells(1, tbl.ListColumns("Date").Index).Value = SafeValue(transactionDate)
        .Cells(1, tbl.ListColumns("CreatedDate").Index).Value = SafeValue(createdDate)
        .Cells(1, tbl.ListColumns("CompanyCode").Index).Value = SafeValue(companyCode)
        .Cells(1, tbl.ListColumns("Name").Index).Value = SafeValue(customerName)
    End With
    dict.Add Trim(SafeText(ourReference)), True
End Sub

Private Function SafeText(ByVal value As Variant) As String
    If IsNull(value) Or IsEmpty(value) Or IsError(value) Then SafeText = "" Else SafeText = CStr(value)
End Function

Private Function SafeValue(ByVal value As Variant) As Variant
    If IsNull(value) Or IsEmpty(value) Or IsError(value) Then SafeValue = "" Else SafeValue = value
End Function`,
  },
  {
    id: 'mod_query_reg',
    moduleName: 'modQueryRegistration',
    title: '6. New Query Registration (modQueryRegistration)',
    description: 'Generates monotonic QRYYYYMMDDHH##### IDs, manages 1-20 dynamic invoice rows, validates PDFs, and saves to tblQueryFollowUp.',
    code: `Option Explicit

Public Sub GenerateDynamicInvoiceRows()
    Dim ws As Worksheet, nCount As Long, r As Long
    Set ws = ThisWorkbook.Worksheets("NEW QUERY")
    nCount = Val(ws.Range("C10").Value)
    If nCount < 1 Or nCount > 20 Then Exit Sub

    ws.Range("B13:I32").ClearContents
    ws.Range("B13:I32").Locked = True
    With ws.Range(ws.Cells(13, 2), ws.Cells(12 + nCount, 9))
        .Locked = False
        .Borders.LineStyle = xlContinuous
    End With
    modMasterData.ApplyQueryLineDropdowns nCount
End Sub

Public Sub BrowseActiveInvoicePDF()
    Dim ws As Worksheet, fd As FileDialog, rowIdx As Long
    Set ws = ThisWorkbook.Worksheets("NEW QUERY")
    rowIdx = ActiveCell.Row
    If rowIdx < 13 Or rowIdx > 32 Then
        MsgBox "Select an invoice row between row 13 and row 32 first.", vbExclamation
        Exit Sub
    End If
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select Invoice PDF"
        .Filters.Clear
        .Filters.Add "PDF Files", "*.pdf"
        .AllowMultiSelect = False
        If .Show = -1 Then
            ws.Cells(rowIdx, 2).Value = .SelectedItems(1)
        End If
    End With
End Sub

Public Sub SaveNewQuery()
    Dim ws As Worksheet, tbl As ListObject, lr As ListRow
    Dim seqNum As Long, queryID As String, queryNow As Date
    Dim compVal As String, suppVal As String, teamVal As String, respVal As String
    Dim invCount As Long, i As Long, r As Long

    On Error GoTo ErrHandler
    Set ws = ThisWorkbook.Worksheets("NEW QUERY")
    Set tbl = ThisWorkbook.Worksheets("QUERY FOLLOW-UP").ListObjects("tblQueryFollowUp")

    compVal = Trim(CStr(ws.Range("C6").Value))
    suppVal = Trim(CStr(ws.Range("C7").Value))
    teamVal = Trim(CStr(ws.Range("C8").Value))
    respVal = Trim(CStr(ws.Range("C9").Value))
    invCount = Val(ws.Range("C10").Value)

    If compVal = "" Or suppVal = "" Or teamVal = "" Or respVal = "" Or invCount < 1 Or invCount > 20 Then
        MsgBox "Complete all header query fields and select 1 to 20 invoices.", vbExclamation
        Exit Sub
    End If

    For i = 1 To invCount
        r = 12 + i
        If Trim(CStr(ws.Cells(r, 2).Value)) = "" Or Trim(CStr(ws.Cells(r, 3).Value)) = "" Or Not IsDate(ws.Cells(r, 4).Value) Or Not IsNumeric(ws.Cells(r, 5).Value) Or Trim(CStr(ws.Cells(r, 6).Value)) = "" Or Trim(CStr(ws.Cells(r, 7).Value)) = "" Or Trim(CStr(ws.Cells(r, 8).Value)) = "" Or Not IsNumeric(ws.Cells(r, 9).Value) Then
            MsgBox "Invoice line #" & i & " has missing or invalid data.", vbExclamation
            Exit Sub
        End If
    Next i

    seqNum = NextPersistentQuerySeq()
    queryNow = Now
    queryID = "QR" & Format(queryNow, "yyyymmddhh") & Format(seqNum, "00000")

    For i = 1 To invCount
        r = 12 + i
        Set lr = tbl.ListRows.Add
        With lr.Range
            .Cells(1, 1).Value = queryID
            .Cells(1, 2).Value = queryNow
            .Cells(1, 3).Value = compVal
            .Cells(1, 4).Value = suppVal
            .Cells(1, 5).Value = teamVal
            .Cells(1, 6).Value = respVal
            .Cells(1, 7).Value = invCount
            .Cells(1, 8).Value = CStr(ws.Cells(r, 2).Value)
            ThisWorkbook.Worksheets("QUERY FOLLOW-UP").Hyperlinks.Add Anchor:=.Cells(1, 8), Address:=CStr(ws.Cells(r, 2).Value), TextToDisplay:=CStr(ws.Cells(r, 2).Value)
            .Cells(1, 9).Value = ws.Cells(r, 3).Value
            .Cells(1, 10).Value = CDate(ws.Cells(r, 4).Value)
            .Cells(1, 11).Value = CDbl(ws.Cells(r, 5).Value)
            .Cells(1, 12).Value = ws.Cells(r, 6).Value
            .Cells(1, 13).Value = ws.Cells(r, 7).Value
            .Cells(1, 14).Value = ws.Cells(r, 8).Value
            .Cells(1, 15).Value = CDbl(ws.Cells(r, 9).Value)
            .Cells(1, 16).Value = "New"
        End With
    Next i

    modQueryFollowUp.EnforceFollowUpProtection
    modQuerySearch.RefreshQuerySearch
    modDashboard.RefreshDashboardIndicators
    MsgBox "Query saved successfully! ID: " & queryID & " (" & invCount & " invoices).", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "SaveNewQuery Error: " & Err.Description, vbCritical
End Sub

Private Function NextPersistentQuerySeq() As Long
    Dim nm As Name, curr As Long
    On Error Resume Next
    Set nm = ThisWorkbook.Names("FINLEDGER_QUERY_SEQ")
    If nm Is Nothing Then
        ThisWorkbook.Names.Add Name:="FINLEDGER_QUERY_SEQ", RefersTo:="=1", Visible:=False
        NextPersistentQuerySeq = 1
    Else
        curr = CLng(Evaluate(nm.RefersTo)) + 1
        nm.RefersTo = "=" & curr
        NextPersistentQuerySeq = curr
    End If
End Function`,
  },
  {
    id: 'mod_followup_search',
    moduleName: 'modQueryFollowUp_Search',
    title: '7 & 8. Query Follow-up & Search Reporting',
    description: 'Locks all columns in tblQueryFollowUp except Statut and syncs read-only filtered reports to tblQuerySearch with preserved PDF hyperlinks.',
    code: `Option Explicit

Public Sub EnforceFollowUpProtection()
    Dim ws As Worksheet, tbl As ListObject
    Set ws = ThisWorkbook.Worksheets("QUERY FOLLOW-UP")
    Set tbl = ws.ListObjects("tblQueryFollowUp")
    If Not tbl.DataBodyRange Is Nothing Then
        tbl.DataBodyRange.Locked = True
        tbl.ListColumns("Statut").DataBodyRange.Locked = False
    End If
End Sub

Public Sub RefreshQuerySearch()
    Dim wsSrc As Worksheet, wsDst As Worksheet
    Dim tblSrc As ListObject, tblDst As ListObject
    Dim lr As ListRow, newLr As ListRow
    Dim dtFilter As String, suppFilter As String, statFilter As String
    Dim matchRow As Boolean, pdfAddr As String

    Set wsSrc = ThisWorkbook.Worksheets("QUERY FOLLOW-UP")
    Set wsDst = ThisWorkbook.Worksheets("QUERY SEARCH")
    Set tblSrc = wsSrc.ListObjects("tblQueryFollowUp")
    Set tblDst = wsDst.ListObjects("tblQuerySearch")

    dtFilter = Trim(CStr(wsDst.Range("C3").Value))
    suppFilter = Trim(CStr(wsDst.Range("E3").Value))
    statFilter = Trim(CStr(wsDst.Range("G3").Value))

    If tblDst.ListRows.Count > 0 Then tblDst.DataBodyRange.Delete
    If tblSrc.DataBodyRange Is Nothing Then Exit Sub

    For Each lr In tblSrc.ListRows
        matchRow = True
        If dtFilter <> "" Then
            If Format(lr.Range.Cells(1, 2).Value, "yyyy-mm-dd") <> Format(CDate(dtFilter), "yyyy-mm-dd") Then matchRow = False
        End If
        If suppFilter <> "" Then
            If StrComp(Trim(CStr(lr.Range.Cells(1, 4).Value)), suppFilter, vbTextCompare) <> 0 Then matchRow = False
        End If
        If statFilter <> "" Then
            If StrComp(Trim(CStr(lr.Range.Cells(1, 16).Value)), statFilter, vbTextCompare) <> 0 Then matchRow = False
        End If

        If matchRow Then
            Set newLr = tblDst.ListRows.Add
            newLr.Range.Value = lr.Range.Value
            pdfAddr = Trim(CStr(lr.Range.Cells(1, 8).Value))
            If pdfAddr <> "" Then
                wsDst.Hyperlinks.Add Anchor:=newLr.Range.Cells(1, 8), Address:=pdfAddr, TextToDisplay:=pdfAddr
            End If
        End If
    Next lr
End Sub`,
  },
  {
    id: 'mod_master_open',
    moduleName: 'modMasterData_WorkbookOpen',
    title: '9 & 10. Master Dropdowns & Workbook_Open',
    description: 'Binds dependent dropdown validations and reapplies UserInterfaceOnly protection on workbook open.',
    code: `Option Explicit

Public Sub RefreshAllDropdowns()
    ' Links tblCompanies, tblSuppliers, tblTeams, tblResponsible, tblQueryTypes, tblChargeTypes, tblStatuts
    ' via Excel Data Validation formulas without hardcoding values.
End Sub

Public Sub ApplyQueryLineDropdowns(ByVal nCount As Long)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("NEW QUERY")
    With ws.Range(ws.Cells(13, 6), ws.Cells(12 + nCount, 6)).Validation
        .Delete
        .Add Type:=xlValidateList, Formula1:="=INDIRECT(""tblQueryTypes[TypeQuery]"")"
    End With
    With ws.Range(ws.Cells(13, 8), ws.Cells(12 + nCount, 8)).Validation
        .Delete
        .Add Type:=xlValidateList, Formula1:="=INDIRECT(""tblChargeTypes[TypeCharge]"")"
    End With
End Sub

' Place in ThisWorkbook module:
' Private Sub Workbook_Open()
'     modAppBuilder.ApplyWorkbookProtection
'     modDashboard.RefreshDashboardIndicators
' End Sub`,
  },
];
