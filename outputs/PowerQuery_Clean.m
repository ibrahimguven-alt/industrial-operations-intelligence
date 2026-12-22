// CleanBundle query: returned record owns auditable and accepted views.
// SOURCEPATH is a user-edited local path. M execution remains a desktop acceptance test.
let
  SourcePath = "C:\IOI\data\Online Retail.xlsx",
  Source = Excel.Workbook(File.Contents(SourcePath), null, true),
  Raw = Table.PromoteHeaders(Source{0}[Data], [PromoteAllScalars=true]),
  Typed = Table.TransformColumnTypes(Raw,{{"InvoiceNo",type text},{"StockCode",type text},{"Description",type text},{"Quantity",Int64.Type},{"InvoiceDate",type datetime},{"UnitPrice",type number},{"CustomerID",type text},{"Country",type text}},"en-GB"),
  Indexed = Table.AddIndexColumn(Typed,"SourceRow",2,1,Int64.Type),
  OriginalKeys = {"InvoiceNo","StockCode","Description","Quantity","InvoiceDate","UnitPrice","CustomerID","Country"},
  FirstRows = Table.Group(Indexed,OriginalKeys,{{"FirstRow",each List.Min([SourceRow]),Int64.Type}}),
  Joined = Table.NestedJoin(Indexed,OriginalKeys,FirstRows,OriginalKeys,"First",JoinKind.LeftOuter),
  Expanded = Table.ExpandTableColumn(Joined,"First",{"FirstRow"},{"FirstRow"}),
  Dup = Table.AddColumn(Expanded,"ExactDuplicate",each [SourceRow] <> [FirstRow],type logical),
  Normalized = Table.TransformColumns(Dup,{{"InvoiceNo",each if _=null then null else Text.Upper(Text.Trim(_)),type text},{"StockCode",each if _=null then null else Text.Upper(Text.Trim(_)),type text},{"Country",each if _=null then null else Text.Upper(Text.Trim(_)),type text},{"Description",each if _=null then null else Text.Trim(_),type text}}),
  Cancel = Table.AddColumn(Normalized,"IsCancellation",each [InvoiceNo]<>null and Text.StartsWith([InvoiceNo],"C"),type logical),
  Merchandise = Table.AddColumn(Cancel,"IsStockItem",each let c=[StockCode],digits=if c=null then "" else Text.Start(c,5),tail=if c=null then "" else if Text.Length(c)>=5 then Text.Range(c,5) else "" in c<>null and Text.Length(c)>=5 and Text.Length(c)<=7 and Text.Length(Text.Select(digits,{"0".."9"}))=5 and Text.Select(tail,{"A".."Z"})=tail,type logical),
  Extreme = Table.AddColumn(Merchandise,"ExtremeQuantity",each Number.Abs([Quantity])>10000,type logical),
  MissingC = Table.AddColumn(Extreme,"MissingCustomer",each [CustomerID]=null,type logical),
  MissingD = Table.AddColumn(MissingC,"MissingDescription",each [Description]=null,type logical),
  Status = Table.AddColumn(MissingD,"AuditStatus",each if [ExactDuplicate] then "exact_duplicate" else if [UnitPrice]<=0 then "nonpositive_price" else if [Quantity]=0 then "zero_quantity" else if [IsCancellation] and [Quantity]>0 then "cancellation_positive_quantity" else "accepted",type text),
  Revenue = Table.AddColumn(Status,"RevenueGBP",each [Quantity]*[UnitPrice],type number),
  DateOnly = Table.AddColumn(Revenue,"Date",each Date.From([InvoiceDate]),type date),
  Audit = Table.RemoveColumns(DateOnly,{"FirstRow"}),
  Accepted = Table.SelectRows(Audit,each [AuditStatus]="accepted"),
  ProductKeys = Table.Distinct(Table.SelectColumns(Accepted,{"StockCode"}))
in [Audit=Audit,Accepted=Accepted,DimProduct=ProductKeys]
