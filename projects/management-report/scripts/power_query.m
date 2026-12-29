// Power Query code used by the workbook. Each block starts with "//# QueryName | load target".
// "function" and "staging" queries are not loaded to a sheet.

//# fnText | function
// Trims, and turns repeated or non-breaking spaces into single spaces.
(t as any) as text =>
    let s = if t = null then "" else Text.Replace(Text.From(t), Character.FromNumber(160), " ")
    in Text.Combine(List.Select(Text.Split(s, " "), each _ <> ""), " ")

//# fnDate | function
// Reads 2026-11-05, 05/11/2026 (day first), 05 Nov 2026 and 05-Nov-26. Returns null if impossible.
(t as any) as nullable date => try Date.FromText(fnText(t), "en-GB") otherwise null

//# fnAmount | function
// Reads 1234.5, "1,234.50", "$1,234.50", "-$12.00" and accounting-style "(12.00)".
(t as any) as nullable number =>
    let s = Text.Remove(fnText(t), {"$", ",", " "}),
        neg = Text.StartsWith(s, "("),
        n = try Number.FromText(Text.Remove(s, {"(", ")"}), "en-US") otherwise null
    in if n = null then null else if neg then -n else n

//# fnCustomerKey | function
// Makes "NORTHGATE CLINIC", " Northgate  Clinic Ltd." and "Northgate Clinic" match.
(t as any) as text =>
    let s = Text.Remove(Text.Lower(fnText(t)), {".", ","})
    in if Text.EndsWith(s, " limited") then Text.Start(s, Text.Length(s) - 8) else if Text.EndsWith(s, " ltd") then Text.Start(s, Text.Length(s) - 4) else s

//# fnReference | function
// Finds one invoice or bill number in bank text. Two or more numbers return "Several".
(t as any) as nullable text =>
    let s = Text.Upper(fnText(t)),
        digitsOnly = Text.Combine(List.Transform(Text.ToList(s), each if List.Contains({"0".."9"}, _) then _ else " ")),
        numbers = List.Distinct(List.Select(Text.Split(digitsOnly, " "), each Text.Length(_) = 5)),
        prefix = if Text.Contains(s, "INV") then "INV-" else if Text.Contains(s, "BILL") then "BILL-" else null
    in if prefix = null or List.Count(numbers) = 0 then null else if List.Count(numbers) > 1 then "Several" else prefix & numbers{0}

//# fnFolder | function
// Stacks every CSV in one sub-folder, in file-name order, with a row number.
(sub as text) as table =>
    let root = Text.TrimEnd(Text.From(Excel.CurrentWorkbook(){[Name = "SourceFolder"]}[Content]{0}[Column1]), "\"),
        files = Table.Sort(Table.SelectRows(Folder.Files(root & "\" & sub), each Text.Lower([Extension]) = ".csv"), {{"Name", Order.Ascending}}),
        read = Table.AddColumn(files, "Data", (f) => Table.AddColumn(Table.PromoteHeaders(Csv.Document(f[Content], [Delimiter = ",", Encoding = 65001]), [PromoteAllScalars = true]), "Source File", each f[Name])),
        stacked = Table.Combine(read[Data])
    in Table.Buffer(Table.AddIndexColumn(stacked, "Row", 1, 1))

//# Setup_Customers | tblCustomers
let root = Text.TrimEnd(Text.From(Excel.CurrentWorkbook(){[Name = "SourceFolder"]}[Content]{0}[Column1]), "\"),
    t = Table.PromoteHeaders(Csv.Document(File.Contents(root & "\setup\customers.csv"), [Delimiter = ",", Encoding = 65001])),
    typed = Table.TransformColumns(t, {{"Customer", fnText, type text}, {"Terms Days", each Number.FromText(_, "en-US"), Int64.Type}})
in Table.Buffer(typed)

//# Setup_Budget | tblBudget
let root = Text.TrimEnd(Text.From(Excel.CurrentWorkbook(){[Name = "SourceFolder"]}[Content]{0}[Column1]), "\"),
    files = Table.SelectRows(Folder.Files(root & "\setup"), each Text.StartsWith([Name], "budget")),
    all = Table.Combine(List.Transform(files[Content], each Table.UnpivotOtherColumns(Table.PromoteHeaders(Csv.Document(_, [Delimiter = ",", Encoding = 65001])), {"Account"}, "Month", "Amount")))
in Table.TransformColumns(all, {{"Account", fnText, type text}, {"Month", each Date.FromText(_ & "-01", "en-GB"), type date}, {"Amount", fnAmount, type number}})

//# Setup_Categories | staging
let root = Text.TrimEnd(Text.From(Excel.CurrentWorkbook(){[Name = "SourceFolder"]}[Content]{0}[Column1]), "\"),
    t = Table.PromoteHeaders(Csv.Document(File.Contents(root & "\setup\category_map.csv"), [Delimiter = ",", Encoding = 65001]))
in Table.Buffer(Table.TransformColumns(t, {{"Export Category", each Text.Lower(fnText(_)), type text}, {"Account", fnText, type text}}))

//# Stage_Sales | staging
let raw = fnFolder("sales"),
    a = Table.AddColumn(raw, "No", each Text.Upper(fnText([Invoice No])), type text),
    b = Table.AddColumn(a, "D", each fnDate([Invoice Date]), type date),
    c = Table.AddColumn(b, "Amt", each fnAmount([Net Amount]), type number),
    k = Table.AddColumn(c, "Key", each fnCustomerKey([Customer]), type text),
    cust = Table.Buffer(Table.AddColumn(Setup_Customers, "CKey", each fnCustomerKey([Customer]), type text)),
    j = Table.ExpandTableColumn(Table.NestedJoin(k, {"Key"}, cust, {"CKey"}, "C", JoinKind.LeftOuter), "C", {"Customer", "Terms Days"}, {"Cust Name", "Terms"}),
    g = Table.Group(j, {"No"}, {{"T", each Table.AddIndexColumn(Table.Sort(_, {{"Row", Order.Ascending}}), "Seen", 1, 1)}, {"First Amt", each Table.Sort(_, {{"Row", Order.Ascending}})[Amt]{0}}}),
    e = Table.ExpandTableColumn(g, "T", {"Row", "D", "Amt", "Customer", "Cust Name", "Terms", "Product Group", "Applies To", "Source File", "Seen"}),
    issue = Table.AddColumn(e, "Issue", each
        if [No] = "" and [Amt] = null then "Blank row"
        else if [D] = null then "Date cannot be read"
        else if [Amt] = null then "Amount cannot be read"
        else if [Seen] > 1 and [Amt] = [First Amt] then "Repeated row"
        else if [Seen] > 1 then "Same number, different amount"
        else if [Cust Name] = null then "Customer not in customer list" else null, type text),
    keep = Table.AddColumn(issue, "Loaded", each [Issue] = null or [Issue] = "Customer not in customer list", type logical)
in Table.Buffer(Table.Sort(keep, {{"Row", Order.Ascending}}))

//# Sales | tblSales
let s = Table.SelectRows(Stage_Sales, each [Loaded]),
    out = Table.FromRecords(Table.TransformRows(s, (r) => [
        #"Invoice No" = r[No], #"Invoice Date" = r[D], Month = Date.StartOfMonth(r[D]),
        Customer = if r[Cust Name] = null then fnText(r[Customer]) else r[Cust Name],
        #"Product Group" = Text.Proper(fnText(r[Product Group])), Amount = r[Amt],
        #"Applies To" = if fnText(r[Applies To]) = "" then null else Text.Upper(fnText(r[Applies To])),
        Type = if fnText(r[Applies To]) = "" then "Invoice" else "Credit note",
        #"Due Date" = Date.AddDays(r[D], if r[Terms] = null then 30 else r[Terms]), #"Source File" = r[Source File]]),
        type table [Invoice No = text, Invoice Date = date, Month = date, Customer = text, Product Group = text, Amount = number, Applies To = nullable text, Type = text, Due Date = date, Source File = text])
in Table.Sort(out, {{"Invoice Date", Order.Ascending}, {"Invoice No", Order.Ascending}})

//# Stage_Expenses | staging
let raw = fnFolder("expenses"),
    a = Table.AddColumn(raw, "No", each Text.Upper(fnText([Bill No])), type text),
    b = Table.AddColumn(a, "D", each fnDate([Bill Date]), type date),
    c = Table.AddColumn(b, "Amt", each fnAmount([Net Amount]), type number),
    k = Table.AddColumn(c, "Key", each Text.Lower(fnText([Category])), type text),
    j = Table.ExpandTableColumn(Table.NestedJoin(k, {"Key"}, Setup_Categories, {"Export Category"}, "C", JoinKind.LeftOuter), "C", {"Account"}),
    g = Table.Group(j, {"No"}, {{"T", each Table.AddIndexColumn(Table.Sort(_, {{"Row", Order.Ascending}}), "Seen", 1, 1)}, {"First Amt", each Table.Sort(_, {{"Row", Order.Ascending}})[Amt]{0}}}),
    e = Table.ExpandTableColumn(g, "T", {"Row", "D", "Amt", "Supplier", "Category", "Account", "Source File", "Seen"}),
    issue = Table.AddColumn(e, "Issue", each
        if [No] = "" and [Amt] = null then "Blank row"
        else if [D] = null then "Date cannot be read"
        else if [Amt] = null then "Amount cannot be read"
        else if [Seen] > 1 and [Amt] = [First Amt] then "Repeated row"
        else if [Seen] > 1 then "Same number, different amount"
        else if [Account] = null then "No usable category" else null, type text),
    keep = Table.AddColumn(issue, "Loaded", each [Issue] = null or [Issue] = "No usable category", type logical)
in Table.Buffer(Table.Sort(keep, {{"Row", Order.Ascending}}))

//# Expenses | tblExpenses
let s = Table.SelectRows(Stage_Expenses, each [Loaded]),
    out = Table.FromRecords(Table.TransformRows(s, (r) => [
        #"Bill No" = r[No], #"Bill Date" = r[D], Month = Date.StartOfMonth(r[D]), Supplier = fnText(r[Supplier]),
        Account = if r[Account] = null then "Uncategorised" else r[Account], Amount = r[Amt], #"Export Category" = fnText(r[Category]), #"Source File" = r[Source File]]),
        type table [Bill No = text, Bill Date = date, Month = date, Supplier = text, Account = text, Amount = number, Export Category = text, Source File = text])
in Table.Sort(out, {{"Bill Date", Order.Ascending}, {"Bill No", Order.Ascending}})

//# Stage_Bank | staging
let raw = fnFolder("bank"),
    a = Table.AddColumn(raw, "D", each fnDate([Date]), type date),
    b = Table.AddColumn(a, "In", each if fnText([Money In]) = "" then 0 else fnAmount([Money In]), type number),
    c = Table.AddColumn(b, "Out", each if fnText([Money Out]) = "" then 0 else fnAmount([Money Out]), type number),
    d = Table.AddColumn(c, "Bal", each fnAmount([Balance]), type number),
    // The running balance is part of the key, so two genuine payments of the same amount are both kept.
    g = Table.Group(d, {"D", "Description", "Reference", "In", "Out", "Bal"}, {{"T", each Table.AddIndexColumn(Table.Sort(_, {{"Row", Order.Ascending}}), "Seen", 1, 1)}}),
    e = Table.ExpandTableColumn(g, "T", {"Row", "Source File", "Seen"}),
    issue = Table.AddColumn(e, "Issue", each if [D] = null then "Date cannot be read" else if [In] = null or [Out] = null then "Amount cannot be read" else if [Seen] > 1 then "Repeated row" else null, type text)
in Table.Buffer(Table.Sort(Table.AddColumn(issue, "Loaded", each [Issue] = null, type logical), {{"Row", Order.Ascending}}))

//# Bank | tblBank
let s = Table.SelectRows(Stage_Bank, each [Loaded]),
    out = Table.FromRecords(Table.TransformRows(s, (r) => [
        Date = r[D], Description = fnText(r[Description]), Reference = fnText(r[Reference]), #"Money In" = r[In], #"Money Out" = r[Out], Balance = r[Bal],
        #"Matched To" = fnReference(r[Reference] & " " & r[Description]), #"Source File" = r[Source File]]),
        type table [Date = date, Description = text, Reference = text, Money In = number, Money Out = number, Balance = number, Matched To = nullable text, Source File = text])
in out

//# Data_Issues | tblIssues
// Repeated rows are only counted (see Import_Log). Everything that needs a person's decision is listed.
let pick = (t, src, who) => Table.FromRecords(Table.TransformRows(Table.SelectRows(t, each [Issue] <> null and [Issue] <> "Repeated row" and [Issue] <> "Blank row"), (r) => [
        Source = src, #"Source File" = r[Source File], #"Number" = r[No], Name = fnText(Record.Field(r, who)), Amount = r[Amt], Issue = r[Issue],
        Treatment = if r[Loaded] then "Included, please fix" else "Left out, please check"]),
        type table [Source = text, Source File = text, Number = text, Name = text, Amount = number, Issue = text, Treatment = text])
in Table.Combine({pick(Stage_Sales, "Sales", "Customer"), pick(Stage_Expenses, "Expenses", "Supplier")})

//# Import_Log | tblImport
let line = (name, t) => [Source = name, #"Rows Read" = Table.RowCount(t), #"Repeats Left Out" = Table.RowCount(Table.SelectRows(t, each [Issue] = "Repeated row")),
        #"Other Left Out" = Table.RowCount(Table.SelectRows(t, each not [Loaded] and [Issue] <> "Repeated row")), #"Files Read" = List.Count(List.Distinct(t[Source File]))]
in Table.FromRecords({line("Sales", Stage_Sales), line("Expenses", Stage_Expenses), line("Bank", Stage_Bank)},
        type table [Source = text, Rows Read = Int64.Type, Repeats Left Out = Int64.Type, Other Left Out = Int64.Type, Files Read = Int64.Type])
