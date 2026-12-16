// MarginPulse 360. Paste the entire query in Advanced Editor.
// Reads only the immutable table. Output A:AL matches the 38 source and audit columns.
// Existing AM:AO are live Excel selection formulas and must remain in tblCleanedData.
let
    Source = Excel.CurrentWorkbook(){[Name="tblRawData"]}[Content],
    RawNames = Table.ColumnNames(Source),
    Expected = {"Order ID", "Line Number", "Order Date", "Customer ID", "Customer Name", "Segment", "Region", "Sales Channel", "Product ID", "Product Name", "Category", "Subcategory", "Quantity", "Unit Price", "Unit Cost", "Discount", "Sales Amount", "Cost Amount", "Profit Amount", "Order Status"},
    Headers = if RawNames = Expected then Source else error "Expected the 20 approved source fields in order.",
    Indexed = Table.AddIndexColumn(Headers, "Source Row", 2, 1, Int64.Type),
    // Buffer before removing exact copies to retain the first CSV row.
    DistinctRows = Table.Distinct(Table.Buffer(Indexed), RawNames),
    Aliases = [
        #"Category|Breakrom" = "Breakroom",
        #"Category|Facilties" = "Facilities",
        #"Category|Furnture" = "Furniture",
        #"Category|Office Suplies" = "Office Supplies",
        #"Category|Technolgy" = "Technology",
        #"Category|facilities" = "Facilities",
        #"Category|furniture" = "Furniture",
        #"Category|office supplies" = "Office Supplies",
        #"Customer Name|dawn reach alliance" = "Dawn Reach Alliance",
        #"Customer Name|flint pines trust" = "Flint Pines Trust",
        #"Customer Name|meadow crossing studio" = "Meadow Crossing Studio",
        #"Customer Name|pearl woods college" = "Pearl Woods College",
        #"Customer Name|sage field learning center" = "Sage Field Learning Center",
        #"Product Name|Binder Ste" = "Binder Set",
        #"Product Name|Compostable Plate Pakc" = "Compostable Plate Pack",
        #"Product Name|Cup Lid Caes" = "Cup Lid Case",
        #"Product Name|Docking Statino" = "Docking Station",
        #"Product Name|Executive Chari" = "Executive Chair",
        #"Product Name|Floor Cleaner Pakc" = "Floor Cleaner Pack",
        #"Product Name|HD Webcma" = "HD Webcam",
        #"Product Name|Label Sheest" = "Label Sheets",
        #"Product Name|Laptop Stadn" = "Laptop Stand",
        #"Product Name|Paper Cup Caes" = "Paper Cup Case",
        #"Product Name|Recycling Bni" = "Recycling Bin",
        #"Product Name|Reusable Mug Ste" = "Reusable Mug Set",
        #"Product Name|hanging folder box" = "Hanging Folder Box",
        #"Product Name|index card box" = "Index Card Box",
        #"Product Name|legal pad pack" = "Legal Pad Pack",
        #"Product Name|sparkling water case" = "Sparkling Water Case",
        #"Product Name|video bar" = "Video Bar",
        #"Region|Midwset" = "Midwest",
        #"Region|Northeest" = "Northeast",
        #"Region|Soth" = "South",
        #"Region|Wset" = "West",
        #"Region|midwest" = "Midwest",
        #"Region|northeast" = "Northeast",
        #"Region|south" = "South",
        #"Region|west" = "West",
        #"Sales Channel|account manager" = "Account Manager",
        #"Sales Channel|store" = "Store",
        #"Segment|education" = "Education",
        #"Segment|small business" = "Small Business"
    ],
    Bad = "Invalid - Excluded from KPIs",
    Review = "Outlier - Review",
    Trimmed = (v as any) as nullable text =>
        if v = null then null else
        let s = Text.Combine(List.Select(Text.Split(Text.Trim(Text.Clean(Text.From(v,"en-US")))," "), each _ <> ""), " ")
        in if s = "" then null else s,
    Label = (f as text, v as any) as nullable text =>
        let s = Trimmed(v) in if s = null then null else Record.FieldOrDefault(Aliases, f & "|" & s, s),
    NumberValue = (v as any) as nullable number =>
        let s = Trimmed(v) in if s = null then null else try Number.FromText(s, "en-US") otherwise null,
    RoundMoney = (x as number) as number => Number.Round(Number.Round(x, 6), 2, RoundingMode.AwayFromZero),
    TextFields = {"Order ID","Customer ID","Customer Name","Segment","Region","Sales Channel","Product ID","Product Name","Category","Subcategory","Order Status"},
    NumericFields = List.Range(RawNames, 12, 7),
    CleanOne = (r as record) as record =>
        let
            names = List.Transform(TextFields, (f) => Label(f,Record.Field(r,f))),
            txt = Record.FromList(names, TextFields),
            changed = List.AnyTrue(List.Transform(TextFields, (f) => Record.Field(r,f) <> Record.Field(txt,f) and Trimmed(Record.Field(r,f)) <> null)),
            ln = NumberValue(r[Line Number]),
            ds = Trimmed(r[Order Date]),
            alt = if ds = null then false else Text.Contains(ds,"/"),
            dt = if ds = null then null else try Date.FromText(ds,[Format=if alt then "MM/dd/yyyy" else "yyyy-MM-dd", Culture="en-US"]) otherwise null,
            y = if dt = null then null else Date.Year(dt),
            mon = if dt = null then null else Date.Month(dt),
            thurs = if dt = null then null else Date.AddDays(dt,3-Date.DayOfWeek(dt,Day.Monday)),
            week = if thurs = null then null else 1 + Number.IntegerDivide(Date.DayOfYear(thurs)-1,7),
            nums = List.Transform(NumericFields,(f) => NumberValue(Record.Field(r,f))),
            isTwo = Text.Lower(Trimmed(r[Quantity]) ?? "") = "two",
            q = if isTwo then 2 else nums{0},
            p = nums{1}, c = nums{2}, d = nums{3},
            goodQty = if q = null then false else q > 0 and q = Number.RoundDown(q),
            goodRate = if d = null then false else d >= 0 and d <= 1,
            sales = if goodQty and p <> null and p > 0 and goodRate then RoundMoney(q*p*(1-d)) else null,
            cost = if goodQty and c <> null and c > 0 then RoundMoney(q*c) else null,
            gp = if sales = null or cost = null then null else RoundMoney(sales-cost),
            margin = if gp = null or sales = 0 then null else gp/sales,
            band = if not goodRate then null else if d=0 then "0%" else if d<=0.1 then "1-10%" else if d<=0.2 then "11-20%" else if d<=0.3 then "21-30%" else if d<=0.4 then "31-40%" else if d<=0.5 then "41-50%" else "Over 50%",
            ok = not List.Contains(names,null) and ln <> null and dt <> null and gp <> null,
            blanks = List.Transform(List.Select(RawNames,(f)=>Trimmed(Record.Field(r,f)) = null), each "Missing " & _),
            badNumbers = List.Transform(List.Select({0..6},(i)=>nums{i}=null and Trimmed(Record.Field(r,NumericFields{i}))<>null and not (i=0 and isTwo)), (i)=>"Nonnumeric " & NumericFields{i}),
            calculated = {sales,cost,gp},
            diffs = if isTwo then {} else List.Transform(List.Select({0..2},(i)=>nums{i+4}<>null and calculated{i}<>null and nums{i+4}<>calculated{i}), (i)=>"Rebuilt " & NumericFields{i+4}),
            notes = List.Combine({blanks, badNumbers, diffs, List.RemoveNulls({
                if changed then "Label corrected" else null,
                if dt=null and ds<>null then "Invalid date" else if alt then "Date normalized" else null,
                if isTwo then "two = 2" else null,
                if q<>null and not goodQty then "Nonpositive quantity" else null,
                if d<>null and not goodRate then "Discount out of range" else null})}),
            // Screening uses original numeric inputs and original reconciled amounts.
            screen = List.NonNullCount(nums)=7 and goodQty and goodRate and p>0 and c>0 and nums{4}=sales and nums{5}=cost and nums{6}=gp,
            rec = txt & [#"Line Number"=ln, #"Order Date"=dt, Quantity=q, #"Unit Price"=p, #"Unit Cost"=c, Discount=d,
                #"Sales Amount"=sales, #"Cost Amount"=cost, #"Profit Amount"=gp,
                #"Transaction Key"=txt[Order ID]&"-"&Text.From(ln,"en-US"), Year=y,
                Quarter=if dt=null then null else "Q"&Text.From(Date.QuarterOfYear(dt)),
                #"Month Number"=mon, #"Month Name"=if dt=null then null else Date.MonthName(dt,"en-US"),
                #"Year-Month"=if dt=null then null else Date.ToText(dt,[Format="yyyy-MM",Culture="en-US"]),
                Week=week, #"Profit Margin"=margin, #"Discount Band"=band, #"KPI Eligible"=if ok then 1 else 0,
                #"Source Row"=r[Source Row], Screen=screen, Changed=List.Count(notes)>0,
                Notes=Text.Combine(notes & (if goodRate and d>0.5 then {"Discount above 50%"} else {})," / ")]
        in rec,
    Initial = Table.Buffer(Table.FromRecords(List.Transform(Table.ToRecords(DistinctRows), CleanOne))),
    Measures = {"Quantity","Unit Price","Unit Cost","Sales Amount","Cost Amount","Profit Amount"},
    Bounds = (T as table) as record =>
        Record.FromList(List.Transform(Measures,(f)=>
            let xs = Table.Column(T,f),
                q = List.Percentile(xs,{0.25,0.75},[PercentileMode=PercentileMode.ExcelInc]),
                gap = 3*(q{1}-q{0})
            in {Number.Round(q{0}-gap,4),Number.Round(q{1}+gap,4)}), Measures),
    Cutoffs = Table.Buffer(Table.Group(Table.SelectRows(Initial, each [Screen]), {"Product ID"}, {{"Limits", each Bounds(_), type record}})),
    ByProduct = Record.FromList(Cutoffs[Limits], Cutoffs[Product ID]),
    Flagged = Table.AddColumn(Initial, "Outlier Flag", (r)=>
        if not r[Screen] then null else
        let caps=Record.Field(ByProduct,r[Product ID]),
            highOrLow=List.AnyTrue(List.Transform(Measures,(f)=>
                let x=Record.Field(r,f),b=Record.Field(caps,f) in x<b{0} or x>b{1}))
        in if highOrLow then Review else null, type nullable text),
    Class = Table.AddColumn(Flagged,"Data Quality Flag", each if [Outlier Flag]=Review then Review else if [KPI Eligible]=0 then Bad else if [Changed] then "Cleaned" else "Valid",type text),
    Audit = Table.AddColumn(Class,"Audit Note",each Text.Combine(List.RemoveNulls({if [Notes]="" then null else [Notes], if [Outlier Flag]=Review then "Statistical outlier" else null, if [KPI Eligible]=0 then Bad else null}), " / "),type text),
    Kept = Table.Buffer(Table.RemoveColumns(Audit,{"Screen","Changed","Notes"})),
    Eligible = Table.Buffer(Table.SelectRows(Kept,each [KPI Eligible]=1)),
    Mark = (T as table, K as list, Name as text) as table =>
        let g=Table.Group(Eligible,K,{{"FirstRow",each List.Min([Source Row]),Int64.Type}}),
            j=Table.NestedJoin(T,{"Source Row"},g,{"FirstRow"},"Hit",JoinKind.LeftOuter),
            e=Table.ExpandTableColumn(j,"Hit",{"FirstRow"},{"MarkAt"}),
            v=Table.AddColumn(e,Name,each if [MarkAt]=null then 0 else 1,Int64.Type)
        in Table.RemoveColumns(v,{"MarkAt"}),
    Orders = Mark(Kept,{"Order ID"},"Order Entry"),
    Categories = Mark(Orders,{"Order ID","Category"},"Category Entry"),
    Products = Mark(Categories,{"Order ID","Product ID"},"Product Entry"),
    Acquisition = Table.Group(Table.SelectRows(Eligible,each [Order Status]="Completed"),{"Customer ID"},{{"First Completed Year",each List.Min([Year]),Int64.Type}}),
    JoinCustomer = Table.NestedJoin(Products,{"Customer ID"},Acquisition,{"Customer ID"},"History",JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(JoinCustomer,"History",{"First Completed Year"},{"First Completed Year"}),
    Ordered = Table.SelectColumns(Expanded,{"Order ID", "Line Number", "Order Date", "Customer ID", "Customer Name", "Segment", "Region", "Sales Channel", "Product ID", "Product Name", "Category", "Subcategory", "Quantity", "Unit Price", "Unit Cost", "Discount", "Sales Amount", "Cost Amount", "Profit Amount", "Order Status", "Transaction Key", "Year", "Quarter", "Month Number", "Month Name", "Year-Month", "Week", "Profit Margin", "Discount Band", "Data Quality Flag", "Outlier Flag", "KPI Eligible", "Audit Note", "Source Row", "Order Entry", "Category Entry", "Product Entry", "First Completed Year"}),
    Types = Table.TransformColumnTypes(Ordered,List.Transform(TextFields & {"Transaction Key","Quarter","Month Name","Year-Month","Discount Band","Data Quality Flag","Outlier Flag","Audit Note"},each {_,type text})
        & List.Transform({"Quantity","Line Number","Year","Month Number","Week","KPI Eligible","Source Row","Order Entry","Category Entry","Product Entry","First Completed Year"}, each {_,Int64.Type})
        & List.Transform({"Unit Price","Unit Cost","Sales Amount","Cost Amount","Profit Amount"},each {_,Currency.Type})
        & {{"Discount",type number},{"Profit Margin",type number},{"Order Date",type date}},"en-US"),
    Result = Table.Sort(Types,{{"Source Row",Order.Ascending}})
in
    Result
