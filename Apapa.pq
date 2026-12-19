let Source = let
 mode = "@MODE@",
 root = "@ROOT@\" & mode & "\Incoming\Apapa\",
 public = mode = "Public",
 capture = #datetimezone(2026,12,19,7,49,31,0,0),
 parse = (v,short) => try DateTime.FromText(if short then Text.Start(v,6)&"20"&Text.Range(v,6) else Text.AfterDelimiter(v,", "),[Format=if short then "dd/MM/yyyy hh:mm tt" else "MMMM d, yyyy hh:mm tt",Culture="en-US"]) otherwise null,
 readList = (name,heads,dates,expected) =>
 let
  file = root & name & "\input.csv",
  source = Table.PromoteHeaders(Csv.Document(File.Contents(file),[Delimiter=",",Encoding=65001,QuoteStyle=QuoteStyle.Csv])),
  required = Text.Split(heads,"|"),
  extra = List.Difference(Table.ColumnNames(source),required),
  n = Table.RowCount(source),
  data = if not Table.HasColumns(source,required) then error "Missing header" else if n<>expected then error "Capture count mismatch" else Table.Buffer(source),
  rows = List.Buffer(Table.ToRecords(data)),
  one = (i) =>
   let
    r=rows{i},
    vessel=Record.FieldOrDefault(r,"SHIP",Record.FieldOrDefault(r,"VESSELNAME")),
    vacant=Text.Upper(Text.Trim(vessel))="VACANT",
    times=List.Transform(dates,each Record.Field(r,_)),
    parsed=List.Transform(times,each parse(_,name="Berthed")),
    actual=if name="Expected" then null else if name="Berthed" then parsed{0} else parsed{1},
    qty=Text.Upper(Text.Trim(Record.FieldOrDefault(r,"TONNAGE(IMPORT)",Record.FieldOrDefault(r,"TONNAGE(EXPORT)","")))),
    unit=List.First(List.Select({"FCL","MT"},each Text.EndsWith(qty,_)),null),
    amount=try Number.FromText(if unit=null then qty else Text.Start(qty,Text.Length(qty)-Text.Length(unit)),"en-US") otherwise null,
    issues=Text.Combine(List.RemoveNulls({
      if List.Count(extra)>0 then "Extra columns " & Text.Combine(extra,",") else null,
      if vessel=null or Text.Trim(vessel)="" then "Missing vessel" else null,
      if not vacant and List.Contains(parsed,null) then "Missing or ambiguous time" else null,
      if actual<>null and Date.From(actual)>Date.From(DateTimeZone.RemoveZone(capture)) then "Future actual date" else null,
      if qty<>"" and (unit=null or amount=null or amount<0) then "Check quantity or unit" else null})," | "),
    status=if List.PositionOf(rows,r)<i then "Duplicate" else if issues<>"" then "Quarantined" else "Accepted"
   in Record.Combine({[SourceRow=i+1,Disposition=status,Review=issues,Kind=if vacant then "Vacancy" else "Observation",FirstTime=parsed{0},SecondTime=List.First(List.Skip(parsed),null),Amount=amount,Unit=unit],r}),
  result=if Table.IsEmpty(data) then {[Disposition="Confirmed empty"]} else List.Transform(List.Positions(rows),one)
 in result,
 load=(name,h,d,count) =>
 let
  n=if public then count else if name="Expected" then 3 else 0,
  attempt=try List.Buffer(readList(name,h,d,n)),
  records=if attempt[HasError] then {[Disposition="FAILED",Review=attempt[Error][Message]]} else attempt[Value],
  contextFields=[Mode=mode,Port="Apapa",ListName=name,CaptureFile=if public then "apapa-20261219T074931Z.html" else "Synthetic",CaptureUTC=if public then "2026-12-19 07:49:31" else null,CaptureWAT=if public then "2026-12-19 08:49:31" else null,ExpectedRows=n]
 in List.Transform(records,each Record.Combine({contextFields,_})),
 output=Table.FromRecords(List.Combine({
 load("Expected","SHIP|IMONUMBER|TERMINAL|EXPECTEDTIME(ETA)|LENGTH(M)|AGENT|CARGO|TONNAGE(IMPORT)",{"EXPECTEDTIME(ETA)"},11),
 load("Awaiting","SHIP|IMONUMBER|LOCATION|EXPECTEDTIME(ETA)|DATEOFARRIVAL|LENGTH(M)|AGENT|CARGO|TONNAGE(IMPORT)",{"EXPECTEDTIME(ETA)","DATEOFARRIVAL"},4),
 load("Berthed","BERTH|VESSELNAME|IMONUMBER|LENGTH(M)|BERTHDATE|ETD|ROTATION|AGENT|COMM|SHIPTOFOLLOW",{"BERTHDATE","ETD"},64),
 load("Departed","SHIP|IMONUMBER|ETD|DEPARTUREDATE|BERTH|LENGTH(M)|AGENT|CARGO(EXPORT)|TONNAGE(EXPORT)",{"ETD","DEPARTUREDATE"},82)
 }),null,MissingField.UseNull)
in if not Table.HasColumns(output,"IMONUMBER") then output else Table.TransformColumnTypes(output,{{"IMONUMBER",type text},{"FirstTime",type datetime},{"SecondTime",type datetime}})
 in Source
