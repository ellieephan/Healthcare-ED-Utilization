Attribute VB_Name = "PortfolioReport"
Option Explicit

Public Sub BuildReport()
    Dim book As Workbook, outSheet As Worksheet, src As ListObject
    Dim q As Object, code As String, dest As ListObject, pc As PivotCache, pt As PivotTable
    On Error GoTo Failed
    Set book = ThisWorkbook
    Set src = book.Worksheets("Data").ListObjects("SourceData")
    For Each q In book.Queries
        If q.Name = "PortfolioSummary" Then
            MsgBox "The query already exists. Use RefreshReport or start with a fresh workbook."
            Exit Sub
        End If
    Next q
    For Each outSheet In book.Worksheets
        If outSheet.Name = "Analysis" Then
            MsgBox "Analysis already exists. Use a fresh workbook."
            Exit Sub
        End If
    Next outSheet
    code = code & "let" & vbCrLf
    code = code & "    Source = Excel.CurrentWorkbook(){[Name=""SourceData""]}[Content]," & vbCrLf
    code = code & "    Typed = Table.TransformColumnTypes(Source, {{""Residence"", type text}, {""Age group"", type text}, {""Patients"", Int64.Type}, {""ED visits"", Currency.Type}, {""Any ED visit"", Int64.Type}})," & vbCrLf
    code = code & "    Clean = Table.TransformColumns(Typed, {{""Residence"", Text.Trim, type text}, {""Age group"", Text.Trim, type text}})," & vbCrLf
    code = code & "    Checked = if Table.IsEmpty(Table.SelectRows(Clean, each [Patients] = null or [ED visits] = null or [Any ED visit] = null or [Patients] <= 0 or [ED visits] < 0 or [Any ED visit] < 0 or [Any ED visit] > [Patients] or [Residence] = null or [Age group] = null or [Residence] = """" or [Age group] = """")) then Clean else error ""Check the labels, totals and eligible counts in SourceData.""," & vbCrLf
    code = code & "    Summary = Table.Group(Checked, {""Residence"", ""Age group""}, {{""Records"", each List.Sum([Patients]), Int64.Type}, {""Measure"", each List.Sum([ED visits]), Currency.Type}, {""Eligible"", each List.Sum([Any ED visit]), Int64.Type}})," & vbCrLf
    code = code & "    Ratio = Table.AddColumn(Summary, ""Measure per record"", each [Measure] / [Records], type number)," & vbCrLf
    code = code & "    Rate = Table.AddColumn(Ratio, ""Eligible share"", each [Eligible] / [Records], Percentage.Type)," & vbCrLf
    code = code & "    Sorted = Table.Sort(Rate, {{""Residence"", Order.Ascending}, {""Measure"", Order.Descending}})" & vbCrLf
    code = code & "in" & vbCrLf
    code = code & "    Sorted" & vbCrLf
    Set q = book.Queries.Add("PortfolioSummary", code)
    Set outSheet = book.Worksheets.Add(After:=book.Sheets(book.Sheets.Count))
    outSheet.Name = "Analysis"
    outSheet.Range("A1").Value = "Power Query | Residence and Age group"
    Set dest = outSheet.ListObjects.Add(SourceType:=xlSrcExternal, Source:="OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=PortfolioSummary;Extended Properties="""";", Destination:=outSheet.Range("A3"))
    dest.Name = "QuerySummary"
    With dest.QueryTable
        .CommandType = xlCmdSql
        .CommandText = "SELECT * FROM [PortfolioSummary]"
        .Refresh BackgroundQuery:=False
    End With
    outSheet.Range("J1").Value = "PivotTable | ED visits"
    Set pc = book.PivotCaches.Create(xlDatabase, dest.Range.Address(True, True, xlR1C1, True))
    Set pt = pc.CreatePivotTable(outSheet.Range("J3"), "ReportPivot")
    With pt
        .PivotFields("Age group").Orientation = xlRowField
        .PivotFields("Residence").Orientation = xlColumnField
        .AddDataField .PivotFields("Measure"), "Total ED visits", xlSum
        .DataFields(1).NumberFormat = "#,##0.00"
    End With
    outSheet.Columns("A:U").AutoFit
    outSheet.Columns("F").NumberFormat = "0.00"
    outSheet.Columns("G").NumberFormat = "0.0%"
    Exit Sub
Failed:
    MsgBox "Setup stopped. Start with a clean copy. " & Err.Description, vbExclamation
End Sub

Public Sub RefreshReport()
    On Error GoTo Failed
    With ThisWorkbook.Worksheets("Analysis")
        .ListObjects("QuerySummary").QueryTable.Refresh BackgroundQuery:=False
        .PivotTables("ReportPivot").RefreshTable
    End With
    ThisWorkbook.Worksheets("Dashboard").Calculate
    Exit Sub
Failed:
    MsgBox "Run BuildReport first and check the source table. " & Err.Description, vbExclamation
End Sub

Public Sub ExportDashboard()
    Dim target As Variant
    On Error GoTo Failed
    target = Application.GetSaveAsFilename("Healthcare-ED-Utilization.pdf", "PDF Files (*.pdf), *.pdf")
    If VarType(target) = vbBoolean Then Exit Sub
    With ThisWorkbook.Worksheets("Dashboard")
        .Calculate
        With .PageSetup
            .PrintArea = "$A$1:$H$23"
            .Orientation = xlLandscape
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = 1
        End With
        .ExportAsFixedFormat Type:=xlTypePDF, Filename:=CStr(target)
    End With
    Exit Sub
Failed:
    MsgBox "PDF export stopped. " & Err.Description, vbExclamation
End Sub
