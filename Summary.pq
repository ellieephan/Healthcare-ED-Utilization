let
    Source = Excel.CurrentWorkbook(){[Name="SourceData"]}[Content],
    Typed = Table.TransformColumnTypes(Source, {{"Residence", type text}, {"Age group", type text}, {"Patients", Int64.Type}, {"ED visits", Currency.Type}, {"Any ED visit", Int64.Type}}),
    Clean = Table.TransformColumns(Typed, {{"Residence", Text.Trim, type text}, {"Age group", Text.Trim, type text}}),
    Checked = if Table.IsEmpty(Table.SelectRows(Clean, each [Patients] = null or [ED visits] = null or [Any ED visit] = null or [Patients] <= 0 or [ED visits] < 0 or [Any ED visit] < 0 or [Any ED visit] > [Patients] or [Residence] = null or [Age group] = null or [Residence] = "" or [Age group] = "")) then Clean else error "Check the labels, totals and eligible counts in SourceData.",
    Summary = Table.Group(Checked, {"Residence", "Age group"}, {{"Records", each List.Sum([Patients]), Int64.Type}, {"Measure", each List.Sum([ED visits]), Currency.Type}, {"Eligible", each List.Sum([Any ED visit]), Int64.Type}}),
    Ratio = Table.AddColumn(Summary, "Measure per record", each [Measure] / [Records], type number),
    Rate = Table.AddColumn(Ratio, "Eligible share", each [Eligible] / [Records], Percentage.Type),
    Sorted = Table.Sort(Rate, {{"Residence", Order.Ascending}, {"Measure", Order.Descending}})
in
    Sorted
