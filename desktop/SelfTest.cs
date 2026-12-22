using System.IO.Compression;
using Microsoft.Data.Sqlite;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;

namespace RequestSummary;
static class SelfTest
{
    public static void Log(string message) => File.AppendAllText(Path.Combine(AppContext.BaseDirectory, "self-test.log"),message+"\n");
    static void Sample(string path, int only=0)
    {
        using var zip = ZipFile.Open(path,ZipArchiveMode.Create);
        void Add(string name,string xml) {
            using var writer=new StreamWriter(zip.CreateEntry(name).Open());
            writer.Write(xml);
        }
        const string rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string main="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string pack="http://schemas.openxmlformats.org/package/2006/relationships";
        string[] names=["PO","GR","Request"];
        string[][] sets=[
            ["Pur. Doc.|Item|Material|PO Quantity|OUn|Doc. Date|Short Text|Purchase Requisition","4800000211|10|123|8|EA|2026-10-10|Vòng bi|001235","4500000211|10|123|2|EA|2026-11-11|Vòng bi"],
            ["Purchase order|Item|Material|Movement Type|Quantity|Unit|Posting Date","4800000211|10|123|101|6|EA|2026-10-11","4800000211|10|123|102|1|EA|2026-10-12"],
            ["SAP No|Requested date|Qty need to order|Status|PO No.|Unit|Description|File Name|Amount(EUR)","123|2026-10-01|8|Done|4800000211|EA|Vòng bi|Test_WK40.xlsx|40"]
        ];
        if(only==3&&path.Contains("WK32"))sets[2]=[sets[2][0].Replace("|PO No.",""),sets[2][1].Replace("|4800000211","")];
        if(only==2)sets[1]=[sets[1][0],sets[1][path.Contains("2025")?1:2]];
        if(only==3&&path.Contains("WK48")){
            sets[2][0]+="|PR No.";
            sets[2][1]=sets[2][1].Replace("4800000211","4500000211")+"|0044";
        }
        if(only==3&&path.EndsWith("WK43.xlsx")){
            sets[2][0]=sets[2][0].Replace("SAP No","SAP Number").Replace("Requested date","Request date")+"|Optional WK43";
            sets[2][1]+="|Only43";
        }
        string sheets="",refs="",types="";
        for(int i=1;i<=3;i++) {
            if(only!=0 && only!=i)continue;
            if(only!=0) names[i-1]="Sheet1";
            var rows=sets[i-1].Select((line,n)=>"<row r='"+(n+1)+"'>"+string.Concat(line.Split('|').Select((v,j)=>
                $"<c r='{(char)('A'+j)}{n+1}' t='inlineStr'><is><t>{v}</t></is></c>"))+"</row>");
            Add($"xl/worksheets/sheet{i}.xml",$"<worksheet xmlns='{main}'><sheetData>{string.Concat(rows)}</sheetData></worksheet>");
            sheets+=$"<sheet name='{names[i-1]}' sheetId='{i}' r:id='rId{i}'/>";
            refs+=$"<Relationship Id='rId{i}' Type='{rel}/worksheet' Target='worksheets/sheet{i}.xml'/>";
            types+=$"<Override PartName='/xl/worksheets/sheet{i}.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>";
        }
        Add("[Content_Types].xml",$"<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/>{types}</Types>");
        Add("_rels/.rels",$"<Relationships xmlns='{pack}'><Relationship Id='rId1' Type='{rel}/officeDocument' Target='xl/workbook.xml'/></Relationships>");
        Add("xl/workbook.xml",$"<workbook xmlns='{main}' xmlns:r='{rel}'><sheets>{sheets}</sheets></workbook>");
        Add("xl/_rels/workbook.xml.rels",$"<Relationships xmlns='{pack}'>{refs}</Relationships>");
    }
    public static string FileFor(string root,string kind) => Path.Combine(root,kind,"Excel "+kind+".xlsx");
    public static void Prepare(string root, LocalData data)
    {
        File.WriteAllText(Path.Combine(root,"ME56.txt"),"""
            |  Requisn    Item     Requested Qty   Un  Deliv. Date |
            |  S C R OTy. I A      Ordered Qty     Un  Release Date |
            |X 123       Vong bi |
            |  001235   00010           8 EA D 15.10.2026 |
            |  N B   NB                    02.10.2026 |
            |  Last PO 9999999999 |
            """);
        var fixture=Environment.GetEnvironmentVariable("ME56_FIXTURE");
        if(!string.IsNullOrEmpty(fixture)){
            var inputs=new Dictionary<string,Source>{
                ["PO"]=ExcelSources.Inspect(Path.Combine(fixture,"PO.xlsx"),"PO"),
                ["GR"]=ExcelSources.Inspect(Path.Combine(fixture,"Material document list.xlsx"),"GR"),
                ["Request"]=ExcelSources.Inspect(Directory.GetFiles(fixture,"*WK48.xlsx").Single(),"Request"),
                ["ME56"]=Me56.Inspect(Path.Combine(fixture,"ME56.txt"))
            };
            var actual=ExcelSources.Stage(inputs,inputs.ToDictionary(k=>k.Key,k=>k.Value.Sheet==""?k.Value.Options.First():k.Value.Sheet));
            Log($"ME56 {actual.Entries.Count}, distinct {actual.Entries.Select(x=>x.Pr).Distinct().Count()}, WK48 {actual.Sheets["Request"].Count-1}, filled {actual.Plans.Single().PrChanges.Count}, flags {actual.Plans.Single().Conflicts.Count}");
            if(actual.Entries.Count!=188||actual.Entries.Select(x=>x.Pr).Distinct().Count()!=177||actual.Sheets["Request"].Count!=19||actual.Plans.Single().PrChanges.Count!=3||actual.Plans.Single().Notes.Count!=16)throw new Exception("ME56 real file regression");
            var weekly=actual.Plans.Single();
            if(!weekly.PrChanges.Select(x=>x.Pr).SequenceEqual(new[]{"33853576","33787353","33854014"})||
                !weekly.Notes[10].StartsWith("Lệch")||weekly.Notes.Values.Count(x=>x.Contains("Không thấy SAP"))!=15)throw new Exception("Wrong ME56 review");
            var copy=Path.Combine(root,"review-copy.xlsx");
            File.Copy(weekly.Path,copy);
            AutoPO.Patch(copy,weekly);
            inputs["Request"]=ExcelSources.Inspect(copy,"Request");
            var replay=ExcelSources.Stage(inputs,inputs.ToDictionary(k=>k.Key,k=>k.Value.Sheet==""?k.Value.Options.First():k.Value.Sheet));
            if(replay.Plans.Single().Notes.Count!=0||replay.Plans.Single().PrChanges.Count!=0)throw new Exception("Review changes on rescan");
            using(var archive=ZipFile.OpenRead(copy)){
                using var reader=new StreamReader(archive.GetEntry("xl/worksheets/sheet1.xml")!.Open());
                var xml=reader.ReadToEnd();
                if(!xml.Contains("LEFT($")||!xml.Contains("33854014")||!xml.Contains("RS PR Review"))throw new Exception("Missing Excel highlighting");
            }
            Log("PASS WK48 3 PRs, 15 absent, 1 quantity warning, workbook formatting and repeat import");
        }
        var reverse=new ImportBatch(new(),new(){
            ["PO"]=[["Pur. Doc.","Material","PO Quantity","OUn","Purch. Req."],["4811","A",2,"PC","0012"],["4812","B",3,"PC","0013"],["4813","C",5,"PC","0014"],["4814","D",7,"PC","0015"]],
            ["Request"]=[["SAP No","Qty need to order","Unit","PO No.","PR No.","RS PR Review"],["A",3,"PC","4811","",""],["B",3,"PC","","",""],["C",2,"PC","","",""],["D",7,"PC","","0015",""]]
        },"");
        var reversePlan=new EditPlan("","",[1,2,3,4,5],3,4);
        reverse.Plans.Add(reversePlan);
        Me56.Prepare(reverse,Me56.Inspect(Path.Combine(root,"ME56.txt")),new());
        AutoPO.Match(reverse);
        if(!reversePlan.PrChanges.Select(x=>x.Pr).SequenceEqual(new[]{"0012","0013"})||
            !reversePlan.Changes.Select(x=>x.Po).Order().SequenceEqual(new[]{"4812","4814"})||
            !reversePlan.Notes[2].Contains("Lệch")||!reversePlan.Notes[4].Contains("Đề xuất"))throw new Exception("PO reverse lookup");
        Log("PASS Purch. Req. with SAP absent from ME56, linked PO, unique pair, quantity review and reverse PR");
        var legacy=Path.Combine(root,"all.xlsx");
        Sample(legacy);
        var old=ExcelSources.Kinds.ToDictionary(k=>k,k=>new Source(legacy,k,[k]));
        var oldBatch=ExcelSources.Stage(old,ExcelSources.Kinds.ToDictionary(k=>k,k=>k));
        if(oldBatch.Sheets["PO"].Count!=3)throw new Exception("Old workbook failed");
        var wk42=Path.Combine(root,"WK42.xlsx");var wk43=Path.Combine(root,"WK43.xlsx");
        Sample(wk42,3);Sample(wk43,3);
        var mixed=new Dictionary<string,Source>(old){["GR"]=ExcelSources.SelectFiles([wk42,wk43],"GR")};
        var selected=mixed.ToDictionary(x=>x.Key,x=>x.Value.Sheet);
        try{ExcelSources.Stage(mixed,selected);throw new Exception("Request accepted in GR");}
        catch(InvalidDataException ex)when(ex.Message.Contains("WK42.xlsx")&&ex.Message.Contains("Material document list")){}
        Log("PASS wrong Request source in GR gives corrective instructions");
        foreach(var paths in new[]{new[]{wk42,wk43},new[]{wk43,wk42}}){
            mixed["GR"]=old["GR"];mixed["Request"]=ExcelSources.SelectFiles(paths,"Request");
            var weeklyRows=ExcelSources.Stage(mixed,mixed.ToDictionary(x=>x.Key,x=>x.Value.Sheet)).Sheets["Request"];
            var optional=Array.IndexOf(weeklyRows[0],"Optional WK43");
            if(optional<0||weeklyRows.Count!=3||weeklyRows.Skip(1).Count(r=>Equals(r[optional],"Only43"))!=1||
                weeklyRows.Skip(1).Any(r=>AutoPO.Cell(r,0)!="123"))throw new Exception("Weekly alignment");
        }
        Log("PASS WK42/WK43 optional headers in either order");
        int n=0;
        foreach(var kind in ExcelSources.Kinds) {
            Directory.CreateDirectory(Path.Combine(root,kind));
            n++;
            if(kind=="PO")Sample(FileFor(root,kind),n);
            else{
                foreach(var name in kind=="GR"?new[]{"Material document list 2025.XLSX","Material document list 2026.xlsx"}:new[]{"Order sparepart list of ME56_5244_WK32.xlsx","Order sparepart list of ME56_5244_WK48.xlsx"})
                    Sample(Path.Combine(root,kind,name),n);
                File.WriteAllText(Path.Combine(root,kind,"~$locked.xlsx"),"temp");
                Directory.CreateDirectory(Path.Combine(root,kind,"other"));
                File.WriteAllText(Path.Combine(root,kind,"other","ignore.xlsx"),"ignore");
            }
        }
        Log("PASS old workbook and two multi-file directories");
        var test=new LocalData(Path.Combine(root,"accounts"));
        test.SignIn("setup","test-demo-1");
        test.ChangePassword("test-demo-1","test-demo-2");
        test.SignOut();
        try { test.SignIn("login","test-demo-1"); throw new Exception("Accepted wrong password"); }
        catch(UnauthorizedAccessException) {}
        test.SignIn("login","test-demo-2");
        test.SignIn("view","");
        try { new ReportStore(root,test).Save(oldBatch,default); throw new Exception("Viewer edited source"); }
        catch(UnauthorizedAccessException) {}
        Log("PASS password rotation, incorrect password and native viewer restrictions");
    }
    public static async Task Exercise(CoreWebView2 web,string root)
    {
        async Task Wait(string check,string step) {
            for (int i=0;i<120;i++) {
                await Task.Delay(120);
                if(await web.ExecuteScriptAsync("Boolean("+check+")")=="true") { Log("PASS "+step); return; }
            }
            throw new Exception(step+" "+await web.ExecuteScriptAsync("document.body.innerText.slice(0,800)+document.querySelector('#sync-info')?.textContent"));
        }
        Task Run(string code)=>web.ExecuteScriptAsync(code);
        await Wait("window.POGR && document.querySelector('#admin')","Report initialized");
        await Wait("""
            (()=>{
              const po=[['Pur. Doc.','Item','Material','PO Quantity','OUn'],['4801','10','A',8,'EA'],['4802','20','A',5,'EA'],['4801','30','B',2,'EA']];
              const gr=[['Purchase order','Item','Material','Movement Type','Quantity','Unit'],['4801','99','A','101',3,'EA'],['4802','20','A','101',5,'EA'],['4801','10','B','101',2,'EA']];
              const rows=POGR.buildReport(po,gr,false,false).rows;
              const req=[['SAP No','Requested date','Qty need to order'],['A','2026-11-26',8]];
              const opts={poReady:true,grReady:true};
              const missing=POGR.buildRequestReport(req,rows,opts)[0];
              req[0].push('PO No.');req[1].push('4801');
              const found=POGR.buildRequestReport(req,rows,opts)[0];
              po.push(['4801','99','A',3,'EA']);
              const split=POGR.buildReport(po,gr,false,false).rows;
              return missing.link==='missing' && missing.matches.length===0 && found.grQty===3 && rows[1].grQty===5 && rows[2].grQty===2 && split[0].grQty===0 && split[3].grQty===3;
            })()
            ""","SAP plus PO isolation, missing PO and repeated item split");
        await Run("document.querySelector('#admin').click()");
        await Wait("!document.querySelector('#auth').hidden","Admin setup");
        await Run("document.querySelector('#pass').value=document.querySelector('#repeat').value='test-offline-1'; document.querySelector('#sign').click()");
        await Wait("!document.querySelector('#source-warning').hidden && !document.querySelector('#upload-btn').disabled","No source on first launch");
        await Run("document.querySelector('#upload-btn').click()");
        await Wait("document.querySelector('#pick-PO') && !document.querySelector('#pick-PO').disabled","Source manager");
        foreach(var kind in ExcelSources.Kinds) {
            string prefix=kind=="GR"?"folder":"pick";
            string selected=kind=="PO"?"Sheet1":ExcelSources.Auto;
            await Run($"document.querySelector('#{prefix}-{kind}').click()");
            await Wait($"document.querySelector('#sheet-{kind}').value==='{selected}' && !document.querySelector('#pick-{kind}').disabled",kind+" single-sheet auto selection");
        }
        await Wait("document.querySelectorAll('#path-Request .remove-source').length===2","Multi-file selection");
        await Run("document.querySelectorAll('#path-Request .remove-source')[1].click()");
        await Wait("!document.querySelector('#append-Request').disabled && document.querySelector('#sheet-Request').value==='Sheet1'","Remove one file");
        await Run("document.querySelector('#append-Request').click()");
        await Wait("document.querySelectorAll('#path-Request .remove-source').length===2 && !document.querySelector('#sync-data').disabled","Append and ignore repeated paths");
        await Run("document.querySelector('#me56-pick').click()");
        await Wait("!document.querySelector('#me56-clear').hidden && !document.querySelector('#sync-data').disabled","Select ME56 text export");
        await Run("document.querySelector('#sync-data').click()");
        await Wait("document.querySelector('#sync-data').textContent==='Ghi PR/PO vào Excel và lưu .db'","Preview");
        var dbPath=Path.Combine(root,"RequestSummary.db");
        if(File.Exists(dbPath)) throw new Exception("Wrote without confirmation");
        await Run("document.querySelector('#sync-data').click()");
        await Wait("document.querySelectorAll('#report-body tr[data-report-row]').length===1 && POGR.getRequestState().rows[0].grQty===5 && POGR.getRequestState().rows[0].link==='partial' && !document.querySelector('#upload-btn').disabled","PO prefix filter, 101/102 and Request link");
        await Run("document.querySelector('#toggle-layout').click(); document.querySelector('#report-body tr').click()");
        await Wait("document.querySelector('#report-body .row-selected') && getComputedStyle(document.querySelector('#po-gr-panel .kpis')).display==='none'","Compact view and row highlight");
        await Run("document.querySelector('#toggle-layout').click();document.querySelector('#tab-request-dashboard').click()");
        await Wait("document.querySelector('#dash-detail-body tr')","Dashboard");
        var reader=new LocalData(root);
        reader.SignIn("login","test-offline-1");
        var store=new ReportStore(root,reader);
        var sources=store.Sources();
        if(!store.Prior().Contains(("123","001235")))throw new Exception("ME56 missing PR history");
        Log("PASS ME56 persisted SAP and PR");
        await Wait("POGR.getRequestState().rows[1].review.includes('Không thấy cặp')","PR review in report after save");
        if(sources.Values.Select(s=>s.Path).Distinct().Count()!=4)throw new Exception("Missing persisted paths");
        void CheckDatabase() {
            using var db=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=dbPath,Pooling=false,Mode=SqliteOpenMode.ReadOnly}.ConnectionString);
            db.Open();
            using var cmd=db.CreateCommand();
            cmd.CommandText="SELECT (SELECT COUNT(*) FROM PO)=2 AND (SELECT COUNT(*) FROM GR)=2 AND (SELECT COUNT(*) FROM Request WHERE match_status='partial' AND received=5 AND ordered=8)=1 AND (SELECT COUNT(*) FROM sources)=3";
            if(Convert.ToInt32(cmd.ExecuteScalar())!=1)throw new Exception("SQLite snapshot mismatch");
        }
        CheckDatabase();
        Log("PASS SQLite relational tables and saved mappings");
        await Wait("POGR.getRequestState().rows.map(x=>x.week).join(',')==='WK32,WK48'","Actual weekly filenames");
        var choices=sources.ToDictionary(pair=>pair.Key,pair=>pair.Value.Sheet);
        if(sources["Request"].Selected?.Length!=2)throw new Exception("Lost selection");
        var requestCopy=Path.Combine(root,"pending-WK32.xlsx");
        Sample(requestCopy,3);
        var pending=new Dictionary<string,Source>(sources);
        pending["Request"]=ExcelSources.Inspect(requestCopy,"Request");
        var pick=pending.ToDictionary(p=>p.Key,p=>p.Value.Sheet);
        var blocked=ExcelSources.Stage(pending,pick,store.Prior());
        if(blocked.Plans.Any(p=>p.PrChanges.Count!=0||p.Changes.Count!=0))throw new Exception("Reused historical PR");
        Log("PASS previously assigned SAP + PR blocked with old week removed");
        var temporary=Path.Combine(root,"pending.txt");
        var export=File.ReadAllText(sources["ME56"].Path).Replace("001235","009876");
        File.WriteAllText(temporary,export+Environment.NewLine+export.Replace("009876","009877"));
        pending["ME56"]=Me56.Inspect(temporary);
        var tied=ExcelSources.Stage(pending,pick);
        if(tied.Plans.Single().PrChanges.Count!=0||tied.Plans.Single().Conflicts.Count==0)throw new Exception("ME56 tie");
        Log("PASS ME56 same-day alternatives flagged");
        File.WriteAllText(temporary,export);
        var solo=ExcelSources.Stage(pending,pick);
        var edit=solo.Plans.Single();
        if(edit.PrChanges.Single().Pr!="009876"||edit.Changes.Count!=0)throw new Exception("ME56 without PO");
        AutoPO.Patch(requestCopy,edit);
        var saved=ExcelSources.Stage(pending,pick,verify:true).Sheets["Request"];
        if(AutoPO.Cell(saved[1],Array.FindIndex(saved[0],ExcelSources.IsPR))!="009876"||AutoPO.Cell(saved[1],Array.FindIndex(saved[0],ExcelSources.IsPO))!="")throw new Exception("PR only readback");
        Log("PASS ME56 PR written to Excel before PO with Last PO ignored");
        var extra=Path.Combine(root,"extra.xlsx");
        Sample(extra,1);
        var multi=new Dictionary<string,Source>(sources);
        multi["PO"]=ExcelSources.SelectFiles([FileFor(root,"PO"),extra,extra],"PO");
        var checkedBatch=ExcelSources.Stage(multi,choices);
        if(checkedBatch.Sheets["PO"].Count!=5)throw new Exception("Multi PO");
        Log("PASS PO files from two directories and persisted Request list");
        var staged=ExcelSources.Stage(sources,choices);
        if(staged.Plans.Any(p=>p.Add||p.Changes.Count!=0)||Directory.GetFiles(Path.Combine(root,"Request","RequestSummary-Backups"),"*.xlsx",SearchOption.AllDirectories).Length!=2)throw new Exception("Unexpected PO changes on second scan");
        Log("PASS nearest subsequent PO written into missing column, backup and idempotent rescan");
        await Wait("POGR.getRequestState().rows[0].pr==='001235'","PR written and reloaded with leading zeros");
        var probe=new ImportBatch(new(),new(){
            ["PO"]=[["Material","Purchase Order","Document Date"],["A","same","2026-01-01"],["A","near","2026-01-02"],["A","far","2026-02-01"],["B","X","2026-01-02"],["B","Y","2026-01-02"]],
            ["Request"]=[["SAP No","Requested date","PO No."],["A","2026-01-01",""],["B","2026-01-01",""],["A","2026-01-01","manual"]]
        },"");
        probe.Plans.Add(new EditPlan("","",[1,2,3,4],2));
        AutoPO.Match(probe);
        if(probe.Plans[0].Changes.Single().Po!="near"||probe.Plans[0].Ambiguous!=1||!Equals(probe.Sheets["Request"][3][2],"manual"))throw new Exception("Date selection");
        Log("PASS same-day exclusion, tied dates and manual PO preservation");
        var byPr=new ImportBatch(new(),new(){
            ["PO"]=[["Material","Purchase Order","Document Date","Purchase Requisition"],["A","wrong","2026-01-02","1"],["A","right","2025-01-04","2"]],
            ["Request"]=[["SAP No","Requested date","PO No.","PR No."],["A","2026-01-01","","2"],["A","2026-01-01","","2"],["A","2026-01-01","","3"]]
        },"");
        byPr.Plans.Add(new EditPlan("","",[1,2,3,4],2));
        AutoPO.Match(byPr);
        if(byPr.Plans.Single().Changes.Single().Po!="right")throw new Exception("PR priority");
        Log("PASS PR priority, no mismatched fallback and no duplicate assignment");
        var invalid=JsonSerializer.Deserialize<JsonElement>("""{"PO":[["1","","","","","",0,0,0,""],["2","","","","","",0,0,0,""]],"GR":[],"Request":[]}""");
        try { store.Save(staged,invalid); throw new Exception("Accepted incomplete GR"); }
        catch(InvalidDataException e) when(e.Message.Contains("GR")) {}
        CheckDatabase();
        Log("PASS rollback after failed mid-transaction import");
        var again=ExcelSources.Stage(sources,choices);
        if(again.Sheets["GR"].Count!=3||again.Sheets["Request"].Count!=3)throw new Exception("Folder replay");
        Log("PASS repeat scan with temporary and nested files ignored");
        File.WriteAllText(Path.Combine(root,"GR","new.xlsx"),"bad");
        try {ExcelSources.CheckUnchanged(again);throw new Exception("Missed new file");} catch(IOException){}
        Log("PASS changed file list detected before commit");
        foreach(var src in sources.Values)if(src.Selected!=null){foreach(var p in src.Selected)File.Delete(p);}else if(src.Files!=null)Directory.Delete(src.Path,true);else File.Delete(src.Path);
        await Run("document.querySelector('#upload-btn').click()");
        await Wait("document.querySelector('#sync-data').disabled===false && document.querySelector('#sources-modal').open && document.querySelector('#sheet-Request').value==='(Tự chọn sheet)'","Reload source paths");
        await Run("document.querySelector('#sync-data').click()");
        await Wait("document.querySelector('#sync-info').classList.contains('problem') && !document.querySelector('#source-cancel').disabled","Missing file rejected");
        await Run("document.querySelector('#source-cancel').click()");
        await Wait("!document.querySelector('#sources-modal').open","Close sources");
        CheckDatabase();
        await Run("document.querySelector('#logout-btn').click()");
        await Wait("window.POGR && !document.querySelector('#auth-screen').hidden","Logout");
        await Run("document.querySelector('#view').click()");
        await Wait("document.querySelector('#upload-btn').hidden && document.querySelector('#export-btn').hidden && document.querySelector('#manage-users').hidden && POGR.getRequestState().rows[0]?.grQty===5","Viewer loads SQLite while all Excel files are unavailable");
    }
}
