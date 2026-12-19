let
    book = Excel.Workbook(File.Contents("@FILE@"), null, true),
    get = (name) => book{[Item=name, Kind="Table"]}[Data],
    isPublic = "@MODE@" = "Public",
    obs = Table.Buffer(get("Observations")),
    run = get("Runs"){0},
    rows = Table.SelectRows(obs, each [SourceRow] <> null),
    flagged = List.Combine({get("Candidates")[Earlier],get("Candidates")[Later]}),
    refs = Table.AddColumn(rows,"Reference",each run[RunID]&"-"&[ListName]&"-"&Text.From([SourceRow])),
    checked = Table.AddColumn(refs,"Treatment",each
        if [Disposition]<>"Accepted" then [Disposition]
        else if [Kind]="Vacancy" then "Vacant label"
        else if List.Contains(flagged,[Reference]) then "Link review"
        else "Listed row"),
    latest = Table.SelectColumns(checked,{"ListName","SourceRow","Treatment","Review","IMONUMBER","SHIP","VESSELNAME","BERTH","LOCATION","TERMINAL","Reference"},MissingField.UseNull),
    groups = Table.FromRecords(List.Transform({"Expected","Awaiting","Berthed","Departed"},(s)=>
        let sub=Table.SelectRows(latest,each [ListName]=s),
            count=(k)=>Table.RowCount(Table.SelectRows(sub,each [Treatment]=k))
        in [ListName=s,SourceRows=Table.RowCount(sub),Listed=count("Listed row"),Vacant=count("Vacant label"),Held=count("Quarantined"),Duplicates=count("Duplicate"),LinkReview=count("Link review")])),
    clock = if isPublic then DateTime.FromText(Text.From(obs{0}[CaptureWAT]),"en-US") else null,
    complete = if isPublic then List.AllTrue(List.Transform(Table.ToRecords(groups),(g)=>
        let part=Table.SelectRows(obs,each [ListName]=g[ListName])
        in Table.RowCount(part)>0 and part{0}[ExpectedRows]=g[SourceRows] and not List.Contains(part[Disposition],"FAILED"))) else false,
    daily = Table.FromRecords(List.Transform(List.Dates(#date(2026,12,1),31,#duration(1,0,0,0)),(day)=>
        let ok=complete and Date.From(clock)=day and Time.From(clock)<=#time(17,0,0)
        in [Day=Date.ToText(day,"yyyy-MM-dd"),Availability=if ok then "Captured" else "Unavailable",
        RetrievalWAT=if ok then DateTime.ToText(clock,"HH:mm:ss") else null,
        SourceRows=if ok then List.Sum(groups[SourceRows]) else null,ListedRows=if ok then List.Sum(groups[Listed]) else null])),
    cargos = Table.AddColumn(get("Cargo"),"ListName",each Text.BeforeDelimiter(Text.AfterDelimiter([Observation],run[RunID]&"-"),"-")),
    classified = Table.AddColumn(cargos,"Treatment",each if [Status]<>"Accepted" then "Held" else if not List.Contains({"MT","FCL"},[Unit]) or [Amount]=null or [Amount]="" then "Missing quantity or unit" else "Listed"),
    cargo = Table.Group(classified,{"ListName","Direction","Commodity","Unit","Treatment"},{
        {"Lines",each Table.RowCount(_),Int64.Type},
        {"ListedAmount",each if [Treatment]{0}="Listed" then List.Sum(List.Transform([Amount],each Number.From(_,"en-US"))) else null,type nullable number}}),
    events = Table.Buffer(get("Events")),
    ids = List.Distinct(List.Select(get("Calls")[CallID],each _<>null and _<>"")),
    visit = (id)=>
        let e=Table.SelectRows(events,each [CallID]=id and [Kind]="Synthetic" and [Zone]="Test clock" and [Precision]="Minute"),
            point=(label)=>let p=Table.SelectRows(e,each [Event]=label) in if Table.RowCount(p)=1 then DateTime.FromText(p{0}[LocalTime],"en-US") else null,
            a=point("Arrival"), d=point("Departure"), b=point("Berth"), u=point("Unberth"),
            hours=(start,finish)=>if start=null or finish=null or finish<start then null else Duration.TotalHours(finish-start),
            h=hours(a,d)
        in [Visit=id,Arrival=if a=null then null else DateTime.ToText(a,"yyyy-MM-dd HH:mm"),Departure=if d=null then null else DateTime.ToText(d,"yyyy-MM-dd HH:mm"),
            TurnaroundHours=h,ToBerthHours=hours(a,b),AlongsideHours=hours(b,u),
            WeekStart=if d=null then null else Date.ToText(Date.StartOfWeek(Date.From(d),Day.Monday),"yyyy-MM-dd"),
            Month=if d=null then null else Date.ToText(Date.From(d),"yyyy-MM"),
            Coverage=if h=null then "Missing, repeated or reversed boundary" else "Test clock only. No berth boundaries."],
    visits = if isPublic or List.IsEmpty(ids) then #table({"Visit","Arrival","Departure","TurnaroundHours","ToBerthHours","AlongsideHours","WeekStart","Month","Coverage"},{{null,null,null,null,null,null,null,null,"Insufficient data. No verified visits or clock."}}) else Table.FromRecords(List.Transform(ids,visit)),
    period = (key)=>Table.AddColumn(Table.RenameColumns(Table.Group(Table.SelectRows(visits,each Record.Field(_,key)<>null),{key},{
        {"Eligible",each Table.RowCount(_),Int64.Type},{"Completed",each List.NonNullCount([TurnaroundHours]),Int64.Type},
        {"MedianHours",each List.Median(List.RemoveNulls([TurnaroundHours])),type nullable number}}),{{key,"Period"}}),"Basis",each key),
    periods = if isPublic then #table({"Period","Eligible","Completed","MedianHours","Basis"},{{"2026-12",null,null,null,"Insufficient data"}}) else Table.Combine({period("WeekStart"),period("Month")}),
    outputs = [Latest=latest,Counts=groups,Daily=daily,CargoTotals=cargo,Visits=visits,Periods=periods]
in outputs[@OUTPUT@]
