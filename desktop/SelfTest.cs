using System.IO.Compression;
using Microsoft.Web.WebView2.Core;

namespace RequestSummary;
static class SelfTest
{
    public static void Log(string message) => File.AppendAllText(Path.Combine(AppContext.BaseDirectory, "self-test.log"),message+"\n");
    static void Sample(string path, bool omitRequest)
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
            ["Pur. Doc.|Item|Material|PO Quantity|OUn|Doc. Date|Short Text","4800000211|10|123|8|EA|2026-10-10|Vòng bi","4500000211|10|123|2|EA|2026-11-11|Vòng bi"],
            ["Purchase order|Item|Material|Movement Type|Quantity|Unit|Posting Date","4800000211|10|123|101|6|EA|2026-10-11","4800000211|10|123|102|1|EA|2026-10-12"],
            ["SAP No|Requested date|Qty need to order|Status|PO No.|Unit|Description|File Name|Amount(EUR)","123|2026-10-01|8|Done|4800000211|EA|Vòng bi|Test_WK40.xlsx|40"]
        ];
        string sheets="",refs="",types="";
        for(int i=1;i<=(omitRequest?2:3);i++) {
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
    public static void Prepare(string root, LocalData data)
    {
        string path=Path.Combine(root,"Sample.xlsx"), bad=Path.Combine(root,"Missing.xlsx");
        Sample(path,false); Sample(bad,true);
        LocalData.Workbook(path);
        try { LocalData.Workbook(bad); throw new Exception("Missed missing sheet"); }
        catch (InvalidDataException e) when (e.Message.Contains("Request")) {}
        Log("PASS Excel reader and missing Request sheet");
        var test=new LocalData(Path.Combine(root,"accounts"));
        test.SignIn("setup","test-demo-1");
        test.ChangePassword("test-demo-1","test-demo-2");
        test.SignOut();
        try { test.SignIn("login","test-demo-1"); throw new Exception("Accepted wrong password"); }
        catch(UnauthorizedAccessException) {}
        test.SignIn("login","test-demo-2");
        test.SignIn("view","");
        try { test.SetSource(path); throw new Exception("Viewer edited source"); }
        catch(UnauthorizedAccessException) {}
        Log("PASS password rotation, incorrect password and native viewer restrictions");
    }
    public static async Task Exercise(CoreWebView2 web)
    {
        async Task Wait(string check,string step) {
            for (int i=0;i<120;i++) {
                await Task.Delay(120);
                if(await web.ExecuteScriptAsync("Boolean("+check+")")=="true") { Log("PASS "+step); return; }
            }
            throw new Exception(step+" "+await web.ExecuteScriptAsync("document.body.innerText.slice(0,800)"));
        }
        Task Run(string code)=>web.ExecuteScriptAsync(code);
        await Wait("window.POGR && document.querySelector('#admin')","Report initialized");
        await Run("document.querySelector('#admin').click()");
        await Wait("!document.querySelector('#auth').hidden","Admin setup");
        await Run("document.querySelector('#pass').value=document.querySelector('#repeat').value='test-offline-1'; document.querySelector('#sign').click()");
        await Wait("!document.querySelector('#source-warning').hidden && !document.querySelector('#upload-btn').disabled","No source on first launch");
        await Run("document.querySelector('#upload-btn').click()");
        await Wait("document.querySelectorAll('#report-body tr[data-report-row]').length===1 && POGR.getRequestState().rows[0].grQty===5 && POGR.getRequestState().rows[0].link==='partial' && !document.querySelector('#upload-btn').disabled","PO prefix filter, 101/102 and Request link");
        await Run("document.querySelector('#tab-request-dashboard').click()");
        await Wait("document.querySelector('#dash-detail-body tr')","Dashboard");
        await Run("document.querySelector('#logout-btn').click()");
        await Wait("window.POGR && !document.querySelector('#auth-screen').hidden","Logout");
        await Run("document.querySelector('#view').click()");
        await Wait("document.querySelector('#upload-btn').hidden && document.querySelector('#export-btn').hidden && document.querySelector('#manage-users').hidden && POGR.getRequestState().rows[0]?.grQty===5","Viewer loads saved file without credentials");
    }
}
