using System.Globalization;
using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;

namespace RequestSummary;

record Assignment(int Row,string Sap,string Requested,string Po,string Ordered);
record PrFill(int Row,string Sap,string Po,string Pr);
record EditPlan(string Path,string Sheet,List<int> Rows,int Column,int PrColumn=-1,int ReviewColumn=-1)
{
    public Dictionary<int,string> Notes {get;}=new();
    public HashSet<int> Blocked {get;}=new();
    public List<PrFill> PrChanges {get;}=new();
    public List<string> Conflicts {get;}=new();
    public bool Add=>Column<0;
    public List<Assignment> Changes {get;}=new();
    public int Ambiguous {get;set;}
}
static class AutoPO
{
    static int Find(object?[] headers,params string[] keys)=>Array.FindIndex(headers,h=>keys.Contains(ExcelSources.Key(h)));
    public static string Cell(object?[] row,int i)=>i<0 || i>=row.Length?"":Convert.ToString(row[i],CultureInfo.InvariantCulture)?.Trim()??"";
    public static string Code(string s)=>System.Text.RegularExpressions.Regex.Replace(s,@"\.0+$","");
    public static DateTime? Date(string s){
        if(int.TryParse(s,out int n)&&n>=1000&&n<100000)return DateTime.FromOADate(n);
        string[] formats=["yyyy-M-d","yyyy/M/d","d/M/yyyy","d.M.yyyy","d-M-yyyy","d M yyyy"];
        return DateTime.TryParseExact(s,formats,CultureInfo.InvariantCulture,DateTimeStyles.None,out var dt)?dt:null;
    }
    public static void Match(ImportBatch batch){
        var orders=batch.Sheets["PO"];var requests=batch.Sheets["Request"];
        var h=orders[0];
        int sap=Find(h,"material","materialnumber","sap"),po=Find(h,"purdoc","purchaseorder","ponum","ponumber","purchasingdocument"),date=Find(h,"docdate","podate","documentdate");
        int pr=Array.FindIndex(h,ExcelSources.IsPR);
        var lookup=orders.Skip(1).Select(r=>(Sap:Code(Cell(r,sap)),Po:Code(Cell(r,po)),Day:Date(Cell(r,date)),Pr:Code(Cell(r,pr))))
            .Where(x=>x.Sap!=""&&x.Po!="").ToLookup(x=>x.Sap);
        h=requests[0];
        int rs=Find(h,"sapno","sapnumber","material"),rp=Array.FindIndex(h,ExcelSources.IsPO),rd=Find(h,"requesteddate","requestdate"),rr=Array.FindIndex(h,ExcelSources.IsPR);
        if(rp<0)throw new InvalidDataException("Thiếu cột PO sau khi chuẩn hóa.");
        int i=0;
        var tasks=new List<(EditPlan plan,int n,object?[] row,string sap,string po,string pr,DateTime? date)>();
        var used=new HashSet<(string,string)>();
        foreach(var plan in batch.Plans){
            foreach(var n in plan.Rows.Skip(1)){
                var row=requests[++i];
                var material=Code(Cell(row,rs));var existing=Code(Cell(row,rp));
                if(existing!=""&&!used.Add((material,existing)))plan.Conflicts.Add($"Dòng {n} · trùng SAP {material} + PO {existing}");
                tasks.Add((plan,n,row,material,existing,Code(Cell(row,rr)),Date(Cell(row,rd))));
            }
        }
        foreach(var t in tasks.OrderByDescending(t=>t.pr!="").ThenBy(t=>t.date)){
            if(t.plan.Blocked.Contains(t.n)||batch.Sources.ContainsKey("ME56")&&t.pr=="")continue;
            var plan=t.plan;var material=t.sap;var selected=t.po;
            var candidates=lookup[material];
            if(selected==""){
                if(t.pr==""&&t.date==null)continue;
                var available=candidates.Where(x=>!used.Contains((material,x.Po))&&(t.pr!=""?x.Pr==t.pr:x.Day>t.date)).ToList();
                if(t.pr!=""&&available.Select(x=>x.Po).Distinct().Count()>1){
                    plan.Conflicts.Add($"Dòng {t.n} · PR {t.pr} có nhiều PO");continue;
                }
                var first=available.OrderBy(x=>x.Day).FirstOrDefault();
                if(first.Po==null){
                    if(t.pr!="")plan.Conflicts.Add($"Dòng {t.n} · PR {t.pr} chưa có PO phù hợp");
                    continue;
                }
                if(available.Any(x=>x.Day==first.Day&&x.Po!=first.Po)){plan.Ambiguous++;continue;}
                selected=first.Po;
                if(candidates.Where(x=>x.Po==selected&&x.Pr!="").Select(x=>x.Pr).Distinct().Take(2).Count()>1){
                    plan.Conflicts.Add($"Dòng {t.n} · PO {selected} liên kết nhiều PR");continue;
                }
                used.Add((material,selected));
                t.row[rp]=selected;
                plan.Changes.Add(new(t.n,material,t.date?.ToString("dd/MM/yyyy")??"—",selected,first.Day?.ToString("dd/MM/yyyy")??"—"));
            }
            var prs=candidates.Where(x=>x.Po==selected&&x.Pr!="").Select(x=>x.Pr).Distinct().ToArray();
            if(prs.Length>1||prs.Length==1&&t.pr!=""&&prs[0]!=t.pr){
                plan.Conflicts.Add($"Dòng {t.n} · cần kiểm tra PR của PO {selected}");
            }else if(rr>=0&&prs.Length==1&&t.pr==""){
                t.row[rr]=prs[0];
                plan.PrChanges.Add(new(t.n,material,selected,prs[0]));
            }
        }
    }
    static int Col(string? reference){
        int n=0;
        foreach(var c in reference??""){if(c<'A'||c>'Z')break;n=n*26+c-'A'+1;}
        return n;
    }
    static string Letters(int n){
        string s="";
        while(n>0){n--;s=(char)('A'+n%26)+s;n/=26;}
        return s;
    }
    internal static void Patch(string file,EditPlan plan){
        using var zip=ZipFile.Open(file,ZipArchiveMode.Update);
        XDocument Load(string name){
            using var input=(zip.GetEntry(name)??throw new InvalidDataException("Không đọc được "+name)).Open();
            return XDocument.Load(input,LoadOptions.PreserveWhitespace);
        }
        var book=Load("xl/workbook.xml");
        XNamespace ns=book.Root!.Name.Namespace;
        var sheet=book.Descendants(ns+"sheet").Single(x=>(string?)x.Attribute("name")==plan.Sheet);
        var id=sheet.Attributes().Single(x=>x.Name.LocalName=="id").Value;
        var rel=Load("xl/_rels/workbook.xml.rels").Root!.Elements().Single(x=>(string?)x.Attribute("Id")==id);
        var target=new Uri(new Uri("https://local/xl/workbook.xml"),rel.Attribute("Target")!.Value).AbsolutePath.TrimStart('/');
        var doc=Load(target);var root=doc.Root!;
        if(root.Element(ns+"sheetProtection")!=null)throw new IOException("Sheet được bảo vệ.");
        var rows=root.Element(ns+"sheetData")!.Elements(ns+"row").ToDictionary(x=>(int)x.Attribute("r")!);
        var dim=root.Element(ns+"dimension");
        int max=rows.Values.SelectMany(r=>r.Elements(ns+"c")).Select(c=>Col((string?)c.Attribute("r"))).DefaultIfEmpty(0).Max();
        var range=((string?)dim?.Attribute("ref")??"A1").Split(':');
        int last=Math.Max(max,Col(range[^1]));
        int col=plan.Add?last+1:plan.Column+1;
        if(col>16384)throw new IOException("Không còn vị trí thêm cột PO.");
        void Put(int index,string value,bool review=false){
            var row=rows[index];string address=Letters(col)+index;
            var old=row.Elements(ns+"c").FirstOrDefault(x=>(string?)x.Attribute("r")==address);
            if(old!=null && (old.Element(ns+"f")!=null||!review&&(old.Element(ns+"v")!=null||old.Element(ns+"is")!=null)))
                throw new IOException("Ô "+address+" có dữ liệu hoặc công thức.");
            var cell=new XElement(ns+"c",new XAttribute("r",address),new XAttribute("t","inlineStr"),
                new XElement(ns+"is",new XElement(ns+"t",value)));
            if(old!=null){
                cell.SetAttributeValue("s",(string?)old.Attribute("s"));old.ReplaceWith(cell);
            }else{
                var next=row.Elements().FirstOrDefault(x=>x.Name!=ns+"c"||Col((string?)x.Attribute("r"))>col);
                if(next==null)row.Add(cell);else next.AddBeforeSelf(cell);
            }
            row.Attribute("spans")?.Remove();
        }
        if(plan.Add)Put(plan.Rows[0],"PO No.");
        foreach(var change in plan.Changes)Put(change.Row,change.Po);
        int end=col;
        if(plan.PrChanges.Count>0){
            col=plan.PrColumn<0?Math.Max(last,col)+1:plan.PrColumn+1;
            if(col>16384)throw new IOException("Không còn vị trí thêm cột PR.");
            if(plan.PrColumn<0)Put(plan.Rows[0],"PR No.");
            foreach(var change in plan.PrChanges)Put(change.Row,change.Pr);
            end=Math.Max(end,col);
        }
        if(plan.Notes.Count>0){
            col=plan.ReviewColumn<0?Math.Max(last,end)+1:plan.ReviewColumn+1;
            if(col>16384)throw new IOException("Không còn vị trí thêm ghi chú PR.");
            if(plan.ReviewColumn<0)Put(plan.Rows[0],"RS PR Review");
            foreach(var change in plan.Notes)Put(change.Key,change.Value,true);
            end=Math.Max(end,col);
            if(zip.GetEntry("xl/styles.xml") is {} stylesEntry){
                var styles=Load("xl/styles.xml");var sr=styles.Root!;
                var dxfs=sr.Element(ns+"dxfs");
                if(dxfs==null){
                    dxfs=new XElement(ns+"dxfs");
                    var after=sr.Elements().FirstOrDefault(x=>x.Name.LocalName is "tableStyles" or "colors" or "extLst");
                    if(after==null)sr.Add(dxfs);else after.AddBeforeSelf(dxfs);
                }
                int first=plan.Rows[0]+1;
                var marker="N(\"RS PR Review\")";
                foreach(var rule in root.Descendants(ns+"cfRule").Where(x=>x.Elements(ns+"formula").Any(y=>y.Value.Contains(marker))).ToList()){
                    var parent=rule.Parent!;rule.Remove();if(!parent.HasElements)parent.Remove();
                }
                string addr="$"+Letters(col)+first;
                var cf=new XElement(ns+"conditionalFormatting",new XAttribute("sqref","A"+first+":"+Letters(Math.Max(last,end))+rows.Keys.Max()));
                foreach(var (color,expr) in new[]{("FFFFE699",$"LEFT({addr},4)=\"Lệch\""),("FFFFD6D6",$"AND({addr}<>\"\",LEFT({addr},4)<>\"Lệch\")")}){
                    var style=new XElement(ns+"dxf",new XElement(ns+"fill",new XElement(ns+"patternFill",new XElement(ns+"bgColor",new XAttribute("rgb",color)))));
                    var list=dxfs.Elements(ns+"dxf").ToList();
                    int idx=list.FindIndex(x=>XNode.DeepEquals(x,style));
                    if(idx<0){idx=list.Count;dxfs.Add(style);}
                    cf.Add(new XElement(ns+"cfRule",new XAttribute("type","expression"),new XAttribute("dxfId",idx),new XAttribute("priority",cf.Elements().Count()+1),new XElement(ns+"formula",$"AND({marker}=0,{expr})")));
                }
                dxfs.SetAttributeValue("count",dxfs.Elements(ns+"dxf").Count());
                int priority=3;
                foreach(var rule in root.Descendants(ns+"cfRule").OrderBy(x=>(int?)x.Attribute("priority")??int.MaxValue).ToList())rule.SetAttributeValue("priority",priority++);
                var next=root.Elements().FirstOrDefault(x=>x.Name.LocalName is "conditionalFormatting" or "dataValidations" or "hyperlinks" or "printOptions" or "pageMargins" or "pageSetup" or "headerFooter" or "rowBreaks" or "colBreaks" or "drawing" or "legacyDrawing" or "tableParts" or "extLst");
                if(next==null)root.Add(cf);else next.AddBeforeSelf(cf);
                stylesEntry.Delete();
                using var stream=zip.CreateEntry("xl/styles.xml").Open();
                styles.Save(stream,SaveOptions.DisableFormatting);
            }
        }
        col=end;
        if(col>Col(range[^1]))dim?.SetAttributeValue("ref",range[0]+":"+Letters(col)+rows.Keys.Max());
        zip.GetEntry(target)!.Delete();
        using var output=zip.CreateEntry(target).Open();
        doc.Save(output,SaveOptions.DisableFormatting);
    }

    public static void Commit(ImportBatch batch,ReportStore store,JsonElement mapping){
        ExcelSources.CheckUnchanged(batch);
        var ready=new List<(string Original,string Temp,string Backup)>();
        var replaced=new Stack<(string Original,string Backup)>();
        string stamp=DateTime.Now.ToString("yyyyMMdd-HHmmss")+"-"+Guid.NewGuid().ToString("N")[..8];
        try{
            foreach(var plan in batch.Plans.Where(x=>x.Add||x.Notes.Count>0||x.PrChanges.Count>0||x.Changes.Count>0)){
                var folder=Path.GetDirectoryName(plan.Path)!;
                var archive=Path.Combine(folder,"RequestSummary-Backups",stamp);
                Directory.CreateDirectory(archive);
                var temp=Path.Combine(folder,".rs-"+Guid.NewGuid().ToString("N")+".tmp");
                ready.Add((plan.Path,temp,Path.Combine(archive,Path.GetFileName(plan.Path))));
                using(var locked=new FileStream(plan.Path,FileMode.Open,FileAccess.Read,FileShare.None))
                using(var copy=new FileStream(temp,FileMode.CreateNew,FileAccess.Write))locked.CopyTo(copy);
                try{Patch(temp,plan);}catch(Exception ex){throw new IOException(Path.GetFileName(plan.Path)+" · "+ex.Message,ex);}
            }
            if(ready.Count==0){store.Save(batch,mapping);return;}
            ExcelSources.CheckUnchanged(batch);
            foreach(var x in ready){
                File.Replace(x.Temp,x.Original,x.Backup);
                replaced.Push((x.Original,x.Backup));
            }
            var check=ExcelSources.Stage(batch.Sources,batch.Sources.ToDictionary(x=>x.Key,x=>x.Value.Sheet),verify:true);
            if(check.Plans.Any(x=>x.Add||x.PrChanges.Count>0||x.Changes.Count!=0))throw new IOException("Không xác minh được cột PO.");
            foreach(var kind in ExcelSources.Kinds){
                var expected=batch.Sheets[kind];var actual=check.Sheets[kind];
                if(expected.Count!=actual.Count)throw new IOException("Số dòng thay đổi.");
                var indexes=expected[0].Select((v,i)=>(v,i)).Select(x=>Equals(x.v,actual[0].ElementAtOrDefault(x.i))?x.i:Array.IndexOf(actual[0],x.v)).ToArray();
                for(int i=1;i<expected.Count;i++)
                    for(int j=0;j<indexes.Length;j++)
                        if(indexes[j]<0||Cell(expected[i],j)!=Cell(actual[i],indexes[j]))throw new IOException("Kiểm tra lại dữ liệu "+kind+" thất bại ở dòng "+(i+1));
            }
            store.Save(check,mapping);
        }catch(Exception ex){
            var failed=new List<string>();
            foreach(var x in replaced){
                try{File.Copy(x.Backup,x.Original,true);}catch{failed.Add(x.Backup);}
            }
            if(failed.Count>0)throw new IOException("Cần phục hồi thủ công từ "+string.Join(", ",failed),ex);
            throw;
        }finally{foreach(var x in ready)try{File.Delete(x.Temp);}catch(IOException){}}
    }
}
