using System.Globalization;
using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;

namespace RequestSummary;

record Assignment(int Row,string Sap,string Requested,string Po,string Ordered);
record EditPlan(string Path,string Sheet,List<int> Rows,int Column)
{
    public bool Add=>Column<0;
    public List<Assignment> Changes {get;}=new();
    public int Ambiguous {get;set;}
}
static class AutoPO
{
    static int Find(object?[] headers,params string[] keys)=>Array.FindIndex(headers,h=>keys.Contains(ExcelSources.Key(h)));
    static string Cell(object?[] row,int i)=>i<0 || i>=row.Length?"":Convert.ToString(row[i],CultureInfo.InvariantCulture)?.Trim()??"";
    static string Code(string s)=>System.Text.RegularExpressions.Regex.Replace(s,@"\.0+$","");
    static DateTime? Date(string s){
        if(int.TryParse(s,out int n)&&n>=1000&&n<100000)return DateTime.FromOADate(n);
        string[] formats=["yyyy-M-d","yyyy/M/d","d/M/yyyy","d.M.yyyy","d-M-yyyy","d M yyyy"];
        return DateTime.TryParseExact(s,formats,CultureInfo.InvariantCulture,DateTimeStyles.None,out var dt)?dt:null;
    }
    public static void Match(ImportBatch batch){
        var orders=batch.Sheets["PO"];var requests=batch.Sheets["Request"];
        var h=orders[0];
        int sap=Find(h,"material","materialnumber","sap"),po=Find(h,"purdoc","purchaseorder","ponum","ponumber","purchasingdocument"),date=Find(h,"docdate","podate","documentdate");
        var lookup=orders.Skip(1).Select(r=>(Sap:Code(Cell(r,sap)),Po:Code(Cell(r,po)),Day:Date(Cell(r,date))))
            .Where(x=>x.Sap!=""&&x.Po!=""&&x.Day!=null).GroupBy(x=>x.Sap)
            .ToDictionary(g=>g.Key,g=>g.GroupBy(x=>x.Day!.Value).OrderBy(v=>v.Key)
                .Select(v=>(Day:v.Key,Ids:v.Select(x=>x.Po).Distinct().Take(2).ToArray())).ToArray());
        h=requests[0];
        int rs=Find(h,"sapno","sapnumber","material"),rp=Array.FindIndex(h,ExcelSources.IsPO),rd=Find(h,"requesteddate","requestdate");
        if(rp<0)throw new InvalidDataException("Thiếu cột PO sau khi chuẩn hóa.");
        int i=0;
        foreach(var plan in batch.Plans){
            for(int j=1;j<plan.Rows.Count;j++){
                var row=requests[++i];
                if(Cell(row,rp)!="")continue;
                string material=Code(Cell(row,rs));
                if(Date(Cell(row,rd)) is not DateTime requested||!lookup.TryGetValue(material,out var days))continue;
                var first=days.FirstOrDefault(x=>x.Day>requested);
                if(first.Ids==null)continue;
                if(first.Ids.Length>1){plan.Ambiguous++;continue;}
                row[rp]=first.Ids[0];
                plan.Changes.Add(new(plan.Rows[j],material,requested.ToString("dd/MM/yyyy"),first.Ids[0],first.Day.ToString("dd/MM/yyyy")));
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
    static void Patch(string file,EditPlan plan){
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
        void Put(int index,string value){
            var row=rows[index];string address=Letters(col)+index;
            var old=row.Elements(ns+"c").FirstOrDefault(x=>(string?)x.Attribute("r")==address);
            if(old!=null && (old.Element(ns+"f")!=null||old.Element(ns+"v")!=null||old.Element(ns+"is")!=null))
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
            foreach(var plan in batch.Plans.Where(x=>x.Add||x.Changes.Count>0)){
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
            var check=ExcelSources.Stage(batch.Sources,batch.Sources.ToDictionary(x=>x.Key,x=>x.Value.Sheet));
            if(check.Plans.Any(x=>x.Add||x.Changes.Count!=0))throw new IOException("Không xác minh được cột PO.");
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
