using System.Globalization;
using ExcelDataReader;

namespace RequestSummary;

record Member(string Name,string Sheet,int Count,long Modified,long Size);
record Source(string Path, string Sheet, string[] Options, int Count = 0, long Modified = 0, long Size = 0, Member[]? Files = null, string[]? Selected = null);
record ImportBatch(Dictionary<string,Source> Sources, Dictionary<string,List<object?[]>> Sheets, string Updated)
{
    public List<Requisition> Entries {get;set;}=new();
    public List<EditPlan> Plans { get; }=new();
    public object Payload => new { name="RequestSummary.db", updated=Updated, sheets=Sheets, sources=Sources,changes=Plans.Select(x=>new {file=Path.GetFileName(x.Path),add=x.Add,rows=x.Changes,ambiguous=x.Ambiguous,pr=x.PrChanges,notes=x.Notes.Count,conflicts=x.Conflicts}) };
}

static class ExcelSources
{
    public static readonly string[] Kinds=["PO","GR","Request"];
    static FileStream Open(string path)
    {
        if (string.IsNullOrWhiteSpace(path) || !string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("Hãy chọn file .xlsx.");
        return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
    }
    public static Source Inspect(string path, string kind)
    {
        using var file=Open(path);
        using var reader=ExcelReaderFactory.CreateOpenXmlReader(file);
        var options=new List<string>();
        do { options.Add(reader.Name); } while(reader.NextResult());
        var selected=options.FirstOrDefault(n=>n.Trim().Equals(kind,StringComparison.OrdinalIgnoreCase))
            ?? (options.Count==1 ? options[0] : "");
        return new(path,selected,options.ToArray());
    }
    public static ImportBatch Stage(Dictionary<string,Source> draft, Dictionary<string,string> choices,HashSet<(string,string)>? prior=null,bool verify=false)
    {
        var plans=new List<EditPlan>();
        var sources=new Dictionary<string,Source>();
        var sheets=new Dictionary<string,List<object?[]>>();
        foreach (var kind in Kinds)
        {
            try {
                var src=draft[kind];
                if (!choices.TryGetValue(kind,out var sheet) || string.IsNullOrEmpty(sheet))
                    throw new InvalidOperationException("Chưa chọn sheet.");
                if(src.Files==null) {
                    var single=ReadOne(src,sheet,kind=="Request"?plans:null);
                    ValidateHeader(kind,single.rows[0],Path.GetFileName(src.Path));
                    if(kind=="Request")PrepareRequest(single.rows,Path.GetFileName(src.Path));
                    sources[kind]=single.meta;
                    sheets[kind]=single.rows;
                } else {
                    var combined=Combine(src,kind,sheet,plans);
                    sources[kind]=combined.meta;
                    sheets[kind]=combined.rows;
                }
            } catch (Exception ex) { throw new InvalidDataException(kind+" · "+ex.Message,ex); }
        }
        var batch=new ImportBatch(sources,sheets,DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss",CultureInfo.InvariantCulture));
        batch.Plans.AddRange(plans);
        if(draft.TryGetValue("ME56",out var me)){
            if(verify){batch.Sources["ME56"]=me;batch.Entries=Me56.Parse(me.Path);}
            else Me56.Prepare(batch,me,prior??new());
        }
        else if(!verify&&batch.Sheets["PO"][0].Any(IsPR)&&batch.Sheets["PO"].Skip(1).Any(r=>AutoPO.Cell(r,Array.FindIndex(batch.Sheets["PO"][0],IsPR))!=""))
            Me56.Prepare(batch,null,prior??new());
        if(!verify)AutoPO.Match(batch);
        return batch;
    }
    static (Source meta,List<object?[]> rows) ReadOne(Source src,string sheet,List<EditPlan>? plans=null)
    {
        var info=new FileInfo(src.Path);
        var modified=info.LastWriteTimeUtc.Ticks;
        var length=info.Length;
        using var file=Open(src.Path);
        using var reader=ExcelReaderFactory.CreateOpenXmlReader(file);
        var rows=new List<object?[]>();
        var options=new List<string>();
        var positions=new List<int>();
        string? actual=null;
        do {
            options.Add(reader.Name);
            if (!reader.Name.Trim().Equals(sheet.Trim(),StringComparison.OrdinalIgnoreCase)) continue;
            if (actual!=null) throw new InvalidDataException("Tên sheet không rõ ràng.");
            actual=reader.Name;
            int physical=0;
            while (reader.Read()) {
                physical++;
                var n=reader.FieldCount;
                while (n>0 && reader.IsDBNull(n-1)) n--;
                if (n==0) continue;
                var cells=new object?[n];
                for (int i=0;i<n;i++) {
                    cells[i]=reader.GetValue(i) switch {
                DateTime dt=>dt.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture),
                TimeSpan t=>t.ToString(),
                string s=>s.Trim(),
                null=>"",
                var value=>value
                    };
                }
                if (cells.Any(c=>c is not string s || s.Length!=0)){rows.Add(cells);positions.Add(physical);}
            }
        } while(reader.NextResult());
        if (actual==null) throw new InvalidDataException("Không tìm thấy sheet “"+sheet+"”. Hãy chọn lại file.");
        if (rows.Count==0) throw new InvalidDataException("Sheet trống.");
        if(plans!=null){
            var cols=rows[0].Select((h,i)=>(h,i)).Where(x=>IsPO(x.h)).ToArray();
            if(cols.Length>1)throw new InvalidDataException("Có nhiều cột PO. Hãy giữ một cột duy nhất.");
            var prs=rows[0].Select((h,i)=>(h,i)).Where(x=>IsPR(x.h)).ToArray();
            if(prs.Length>1)throw new InvalidDataException("Có nhiều cột PR.");
            var reviews=rows[0].Select((h,i)=>(h,i)).Where(x=>Key(x.h)=="rsprreview").ToArray();
            if(reviews.Length>1)throw new InvalidDataException("Có nhiều cột RS PR Review.");
            plans.Add(new EditPlan(src.Path,actual,positions,cols.Length==0?-1:cols[0].i,prs.Length==0?-1:prs[0].i,reviews.Length==0?-1:reviews[0].i));
        }
        return (new Source(src.Path,actual,options.ToArray(),rows.Count-1,modified,length),rows);
    }
    static string[] FilesIn(string path)
    {
        var files=Directory.EnumerateFiles(path).Where(p=>
            Path.GetExtension(p).Equals(".xlsx",StringComparison.OrdinalIgnoreCase)
            && !Path.GetFileName(p).StartsWith("~$")).OrderBy(p=>p,StringComparer.OrdinalIgnoreCase).ToArray();
        if(files.Length==0)throw new InvalidDataException("Thư mục không có file .xlsx.");
        return files;
    }
    public const string Auto="(Tự chọn sheet)";
    public static Source InspectFolder(string path,string kind)
    {
        var paths=FilesIn(path);
        var template=Inspect(paths[0],kind);
        return new(path,Auto,[Auto,..template.Options],Files:paths.Select(p=>new Member(Path.GetFileName(p),"",0,0,0)).ToArray());
    }
    public static Source SelectFiles(IEnumerable<string> paths,string kind)
    {
        var chosen=paths.Select(p=>Path.GetFullPath(p)).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        if(chosen.Length==0)return new Source("","",[]);
        if(chosen.Any(p=>Path.GetFileName(p).StartsWith("~$")))throw new InvalidDataException("Hãy bỏ file tạm ~$ khỏi danh sách.");
        var first=Inspect(chosen[0],kind);
        if(chosen.Length==1)return first;
        return new(chosen[0],Auto,[Auto,..first.Options],Files:chosen.Select(p=>new Member(Path.GetFileName(p),"",0,0,0)).ToArray(),Selected:chosen);
    }
    static void ValidateHeader(string kind,object?[] header,string filename)
    {
        var keys=header.Select(Key).ToHashSet();
        bool Has(params string[] aliases)=>aliases.Any(keys.Contains);
        bool request=Has("requesteddate","requestdate")||Has("qtyneedtoorder","requiredqty");
        bool gr=Has("movementtype","mvt");
        if(kind!="Request"&&request&&!gr)
            throw new InvalidDataException($"{filename} là dữ liệu Request. Hãy chọn file tuần ở Request. Tại {kind}, bấm Chọn lại file và chọn "+(kind=="GR"?"Material document list (*.xlsx).":"PO.xlsx."));
        if(kind!="GR"&&gr&&!request)
            throw new InvalidDataException($"{filename} là dữ liệu nhập kho. Hãy chọn file này ở GR.");
        var missing=new List<string>();
        void Need(string title,params string[] aliases){if(!Has(aliases))missing.Add(title);}
        if(kind=="Request"){
            Need("SAP No","sapno","sapnumber","material");
            Need("Requested date","requesteddate","requestdate");
            Need("Qty need to order","qtyneedtoorder","requiredqty");
        }else if(kind=="GR"){
            Need("Purchase order","purchaseorder","ponum");
            Need("Material","material","materialnumber");
            Need("Movement Type","movementtype","mvt");
            Need("Quantity","qtyinunitofentry","quantity","qty");
        }
        if(missing.Count>0)throw new InvalidDataException(filename+" thiếu cột "+string.Join(", ",missing)+". Kiểm tra sheet và dòng tiêu đề.");
    }
    static void PrepareRequest(List<object?[]> rows,string filename)
    {
        var headers=rows[0].ToList();
        for(int i=0;i<headers.Count;i++){
            if(i>0&&Key(headers[i-1])=="totalamount" && headers[i] is double)headers[i]="Summary value";
            headers[i]=Key(headers[i]) switch{
                "sapnumber" or "material"=>"SAP No",
                "requestdate"=>"Requested date",
                "requiredqty"=>"Qty need to order",
                _=>headers[i]
            };
            if(IsPR(headers[i]))headers[i]="PR No.";
            if(IsPO(headers[i]))
                headers[i]="PO No.";
        }
        foreach(string name in new[]{"PO No.","PR No.","Status","File Name","RS PR Review"}){
            if(!headers.Any(x=>Key(x)==Key(name)))headers.Add(name);
        }
        int file=headers.FindIndex(x=>Key(x)=="filename");
        rows[0]=headers.ToArray();
        for(int i=1;i<rows.Count;i++){
            var row=rows[i];
            if(row.Length<headers.Count)Array.Resize(ref row,headers.Count);
            if(string.IsNullOrWhiteSpace(row[file]?.ToString()))row[file]=filename;
            rows[i]=row;
        }
    }
    public static bool IsPR(object? v)=>Key(v) is "pr" or "prno" or "prnumber" or "purchaserequisition" or "purchaserequisitionnumber" or "purchreq" or "banfn" or "mapr" or "sopr";
    public static bool IsPO(object? v)=>Key(v) is "pono" or "po" or "purchaseorder" or "ponumber" or "purchasingdocument" or "purdoc";
    public static string Key(object? value)=>string.Concat((value?.ToString()??"").Where(char.IsLetterOrDigit)).ToLowerInvariant();
    static (Source meta,List<object?[]> rows) Combine(Source src,string kind,string choice,List<EditPlan> plans)
    {
        var files=new List<Member>();
        var merged=new List<object?[]>();
        string[]? template=null;
        int fileIndex=-1;
        foreach(var path in src.Selected??FilesIn(src.Path)){
            try {
                var current=Inspect(path,kind);
                var sheet=choice==Auto?current.Sheet:choice;
                if(sheet=="")throw new InvalidDataException("Có nhiều sheet. Chọn tên sheet chung hoặc đặt tên sheet là "+kind+".");
                var (meta,rows)=ReadOne(current,sheet,kind=="Request"?plans:null);
                ValidateHeader(kind,rows[0],"Sheet "+meta.Sheet);
                if(kind=="Request")PrepareRequest(rows,Path.GetFileName(path));
                if(kind=="PO"){
                    var head=rows[0];
                    var col=Array.FindIndex(head,IsPR);
                    if(col<0)rows[0]=[..head,"PR No."];
                    else head[col]="PR No.";
                }
                var names=rows[0].Select(Key).ToArray();
                var keys=names.Select((k,i)=>k+"#"+names.Take(i).Count(x=>x==k)).ToArray();
                if(template==null){
                    template=keys;
                    fileIndex=Array.IndexOf(names,kind=="Request"?"filename":"sourcefile");
                    var header=rows[0];
                    if(fileIndex<0){fileIndex=header.Length;header=[..header,kind=="Request"?"File Name":"Source File"];}
                    merged.Add(header);
                }
                if(kind=="Request"){
                    // Align weekly exports by header, padding absent optional fields.
                    var extra=keys.Where(k=>!template.Contains(k)).ToArray();
                    if(extra.Length>0){
                        template=[..template,..extra];
                        merged[0]=[..merged[0],..extra.Select(k=>rows[0][Array.IndexOf(keys,k)])];
                        for(int r=1;r<merged.Count;r++){
                            var previous=merged[r];
                            Array.Resize(ref previous,template.Length);
                            merged[r]=previous;
                        }
                    }
                }
                var order=template.Select(k=>Array.IndexOf(keys,k)).ToArray();
                if(kind!="Request"&&(order.Contains(-1)||keys.Length!=template.Length))
                    throw new InvalidDataException("Các cột khác file "+files[0].Name+". Kiểm tra dòng tiêu đề.");
                var filename=Path.GetFileName(path);
                for(int n=1;n<rows.Count;n++){
                    var row=rows[n];
                    var output=new object?[merged[0].Length];
                    for(int j=0;j<order.Length;j++)output[j]=order[j]>=0&&order[j]<row.Length?row[order[j]]:"";
                    output[fileIndex]=filename;
                    merged.Add(output);
                }
                files.Add(new(filename,meta.Sheet,rows.Count-1,meta.Modified,meta.Size));
            }catch(Exception ex){throw new InvalidDataException(Path.GetFileName(path)+" · "+ex.Message,ex);}
        }
        return (src with {Sheet=choice,Files=files.ToArray(),Count=merged.Count-1,Modified=files.Max(x=>x.Modified)},merged);
    }
    public static void CheckUnchanged(ImportBatch batch)
    {
        foreach (var (kind,src) in batch.Sources) {
            if(src.Files!=null){
                var paths=src.Selected??FilesIn(src.Path);
                if(paths.Length!=src.Files.Length)throw new IOException(kind+" · Danh sách file đã thay đổi.");
                for(int i=0;i<paths.Length;i++){
                    var file=new FileInfo(paths[i]);
                    var old=src.Files[i];
                    if(file.Name!=old.Name || file.Length!=old.Size || file.LastWriteTimeUtc.Ticks!=old.Modified)
                        throw new IOException(kind+" · "+file.Name+" đã thay đổi. Vui lòng kiểm tra lại.");
                }
                continue;
            }
            var info=new FileInfo(src.Path);
            if (!info.Exists || info.LastWriteTimeUtc.Ticks!=src.Modified || info.Length!=src.Size)
                throw new IOException(kind+" · File vừa thay đổi hoặc không còn truy cập được. Hãy đồng bộ lại.");
        }
    }
}
