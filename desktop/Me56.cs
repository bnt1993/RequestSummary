using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Text.Json;
using Microsoft.Data.Sqlite;

namespace RequestSummary;

record Requisition(string Sap,string Pr,decimal Qty,string Unit,DateTime Release);
static class Me56
{
    public static List<Requisition> Parse(string path){
        var lines=File.ReadAllLines(path,Encoding.UTF8);
        if(!lines.Any(l=>l.Contains("Requisn")&&l.Contains("Requested Qty"))||
           !lines.Any(l=>l.Contains("Release Date")))throw new InvalidDataException("ME56 · Thiếu tiêu đề Requisn, Requested Qty hoặc Release Date.");
        var result=new List<Requisition>();
        for(int i=0;i<lines.Length;i++){
            var start=Regex.Match(lines[i],@"^\|\s*[Xx]?\s+(\d+)\s+");
            if(!start.Success||Regex.IsMatch(lines[i],@"^\|\s+\d+\s+\d{5}\s+[\d.,]+\s+\S+\s+"))continue;
            if(i+2>=lines.Length)throw new InvalidDataException("ME56 · File bị cắt cuối.");
            var row=Regex.Match(lines[i+1],@"^\|\s+(\d+)\s+\S+\s+([\d.,]+)\s+(\S+)\s+");
            var date=Regex.Match(lines[i+2],@"\b\d{2}\.\d{2}\.\d{4}\b");
            if(!row.Success||!decimal.TryParse(row.Groups[2].Value,NumberStyles.Number,CultureInfo.GetCultureInfo("de-DE"),out var q)||
               !DateTime.TryParseExact(date.Value,"dd.MM.yyyy",CultureInfo.InvariantCulture,DateTimeStyles.None,out var d))
                throw new InvalidDataException($"ME56 · Không đọc được số lượng hoặc Release Date ở dòng {i+1}.");
            result.Add(new(start.Groups[1].Value,row.Groups[1].Value,q,row.Groups[3].Value.ToUpperInvariant(),d));
            i+=2;
        }
        if(result.Count==0)throw new InvalidDataException("ME56 · Không có dòng vật tư hợp lệ.");
        return result;
    }
    public static Source Inspect(string path){
        var info=new FileInfo(path);
        var modified=info.LastWriteTimeUtc.Ticks;var size=info.Length;
        var entries=Parse(path);
        return new(path,"ME56",[],entries.Count,modified,size);
    }
    public static void Prepare(ImportBatch batch,Source input,HashSet<(string,string)> prior){
        var info=new FileInfo(input.Path);
        long time=info.LastWriteTimeUtc.Ticks,size=info.Length;
        var entries=Parse(input.Path);
        batch.Sources["ME56"]=input with {Modified=time,Size=size,Count=entries.Count};
        batch.Entries=entries;
        var rows=batch.Sheets["Request"];var header=rows[0];
        int Column(params string[] names)=>Array.FindIndex(header,h=>names.Contains(ExcelSources.Key(h)));
        int sap=Column("sapno","sapnumber","material"),qty=Column("qtyneedtoorder","requiredqty"),unit=Column("unit"),pr=Array.FindIndex(header,ExcelSources.IsPR),po=Array.FindIndex(header,ExcelSources.IsPO);
        if(sap<0||pr<0)throw new InvalidDataException("Request · Thiếu SAP hoặc cột PR.");
        var note=Array.FindIndex(header,h=>ExcelSources.Key(h)=="rsprreview");
        var ph=batch.Sheets["PO"][0];
        int ps=Array.FindIndex(ph,h=>ExcelSources.Key(h) is "material" or "materialnumber" or "sap"),pp=Array.FindIndex(ph,ExcelSources.IsPO),ppr=Array.FindIndex(ph,ExcelSources.IsPR);
        var refs=batch.Sheets["PO"].Skip(1).ToLookup(r=>(AutoPO.Code(AutoPO.Cell(r,ps)),AutoPO.Code(AutoPO.Cell(r,pp))),r=>AutoPO.Code(AutoPO.Cell(r,ppr)));
        string Code(object?[] row,int i)=>AutoPO.Code(AutoPO.Cell(row,i));
        var used=rows.Skip(1).Where(r=>Code(r,pr)!="").ToLookup(r=>(Code(r,sap),Code(r,pr)));
        var bySap=entries.ToLookup(r=>r.Sap);
        var tasks=new List<(EditPlan plan,int line,object?[] row,List<Requisition> choices,string error)>();
        int index=0;
        foreach(var plan in batch.Plans)foreach(var line in plan.Rows.Skip(1)){
            var row=rows[++index];var code=Code(row,sap);var current=Code(row,pr);var existing=Code(row,po);
            var known=refs[(code,existing)].Where(v=>existing!=""&&v!="").Distinct().ToArray();
            var all=bySap[code].ToList();
            var options=all.Where(x=>current!=""?x.Pr==current:!used.Contains((code,x.Pr))&&!prior.Contains((code,x.Pr))&&(known.Length==0||known.Contains(x.Pr))).ToList();
            string error=code==""?"Thiếu SAP":
                current!=""&&used[(code,current)].Count()>1?"Trùng SAP + PR "+current:
                known.Length>1?"PO liên kết nhiều PR":
                current!=""&&known.Length==1&&known[0]!=current?"PR không khớp PO":
                all.Count==0?"Không thấy SAP trong ME56":
                options.Count==0?(current!=""?"Không thấy cặp SAP + PR trong ME56":"PR đã sử dụng hoặc không khớp PO"):
                options.Count>1?"Nhiều dòng PR cho cùng SAP, cần xác nhận":"";
            tasks.Add((plan,line,row,options,error));
        }
        var claims=tasks.Where(t=>t.error==""&&Code(t.row,pr)=="").ToLookup(t=>t.choices[0]);
        foreach(var t in tasks){
            var row=t.row;string reason=t.error;var material=Code(row,sap);
            if(reason==""){
                var match=t.choices.Single();
                if(Code(row,pr)==""&&claims[match].Count()>1)reason="Nhiều Request cùng khớp PR "+match.Pr;
                else{
                    if(Code(row,pr)==""){
                        row[pr]=match.Pr;
                        t.plan.PrChanges.Add(new(t.line,material,Code(row,po),match.Pr));
                    }
                    var q=AutoPO.Cell(row,qty);var u=AutoPO.Cell(row,unit);
                    if(!decimal.TryParse(q.Replace(',','.'),NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out var count)||count!=match.Qty||!u.Equals(match.Unit,StringComparison.OrdinalIgnoreCase))
                        reason=$"Lệch SL/ĐVT · Request {q} {u} · PR {match.Pr} = {match.Qty:G29} {match.Unit}";
                }
            }
            if(reason!=""){
                t.plan.Conflicts.Add($"Dòng {t.line} · SAP {material} · {reason}");
                if(!reason.StartsWith("Lệch"))t.plan.Blocked.Add(t.line);
            }
            if(AutoPO.Cell(row,note)!=reason){
                row[note]=reason;
                t.plan.Notes[t.line]=reason;
            }
        }
    }
    public static void Save(SqliteCommand cmd,ImportBatch batch){
        cmd.Parameters.Clear();
        cmd.CommandText="""
            CREATE TABLE IF NOT EXISTS pr_history(sap TEXT,pr TEXT,release_date TEXT,quantity TEXT,unit TEXT,first_seen TEXT,PRIMARY KEY(sap,pr,release_date,quantity,unit));
            CREATE TABLE IF NOT EXISTS pr_used(sap TEXT,pr TEXT,first_seen TEXT,PRIMARY KEY(sap,pr));
            CREATE TABLE IF NOT EXISTS pr_config(id INTEGER PRIMARY KEY,source TEXT);
            DELETE FROM pr_config;
            """;
        cmd.ExecuteNonQuery();
        if(batch.Sources.TryGetValue("ME56",out var src)){
            cmd.CommandText="INSERT INTO pr_config VALUES(1,$source)";
            cmd.Parameters.AddWithValue("$source",JsonSerializer.Serialize(src));cmd.ExecuteNonQuery();
        }
        cmd.Parameters.Clear();
        cmd.CommandText="INSERT OR IGNORE INTO pr_history VALUES($s,$p,$d,$q,$u,$t)";
        cmd.Parameters.AddWithValue("$t",batch.Updated);
        foreach(var key in new[]{"$s","$p","$d","$q","$u"})cmd.Parameters.Add(key,SqliteType.Text);
        foreach(var x in batch.Entries){
            cmd.Parameters["$s"].Value=x.Sap;cmd.Parameters["$p"].Value=x.Pr;
            cmd.Parameters["$d"].Value=x.Release.ToString("yyyy-MM-dd");cmd.Parameters["$q"].Value=x.Qty.ToString(CultureInfo.InvariantCulture);cmd.Parameters["$u"].Value=x.Unit;cmd.ExecuteNonQuery();
        }
        var rows=batch.Sheets["Request"];
        int sap=Array.FindIndex(rows[0],h=>ExcelSources.Key(h) is "sapno" or "sapnumber" or "material"),pr=Array.FindIndex(rows[0],ExcelSources.IsPR);
        cmd.Parameters.Clear();cmd.CommandText="INSERT OR IGNORE INTO pr_used VALUES($s,$p,$t)";
        cmd.Parameters.AddWithValue("$t",batch.Updated);
        var s=cmd.Parameters.Add("$s",SqliteType.Text);var p=cmd.Parameters.Add("$p",SqliteType.Text);
        foreach(var row in rows.Skip(1)){
            var code=AutoPO.Code(AutoPO.Cell(row,sap));var id=AutoPO.Code(AutoPO.Cell(row,pr));
            if(code==""||id=="")continue;
            s.Value=code;p.Value=id;cmd.ExecuteNonQuery();
        }
    }
}
