using System.Globalization;
using ExcelDataReader;

namespace RequestSummary;

record Source(string Path, string Sheet, string[] Options, int Count = 0, long Modified = 0, long Size = 0);
record ImportBatch(Dictionary<string,Source> Sources, Dictionary<string,List<object?[]>> Sheets, string Updated)
{
    public object Payload => new { name="RequestSummary.db", updated=Updated, sheets=Sheets };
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
    public static ImportBatch Stage(Dictionary<string,Source> draft, Dictionary<string,string> choices)
    {
        var sources=new Dictionary<string,Source>();
        var sheets=new Dictionary<string,List<object?[]>>();
        foreach (var kind in Kinds)
        {
            try {
                var src=draft[kind];
                if (!choices.TryGetValue(kind,out var sheet) || string.IsNullOrEmpty(sheet))
                    throw new InvalidOperationException("Chưa chọn sheet.");
                var info=new FileInfo(src.Path);
                var modified=info.LastWriteTimeUtc.Ticks;
                var length=info.Length;
                using var file=Open(src.Path);
                using var reader=ExcelReaderFactory.CreateOpenXmlReader(file);
                var rows=new List<object?[]>();
                var options=new List<string>();
                string? actual=null;
                do {
                    options.Add(reader.Name);
                    if (!reader.Name.Trim().Equals(sheet.Trim(),StringComparison.OrdinalIgnoreCase)) continue;
                    if (actual!=null) throw new InvalidDataException("Tên sheet không rõ ràng.");
                    actual=reader.Name;
                    while (reader.Read()) {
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
                        if (cells.Any(c=>c is not string s || s.Length!=0)) rows.Add(cells);
                    }
                } while(reader.NextResult());
                if (actual==null) throw new InvalidDataException("Không tìm thấy sheet “"+sheet+"”. Hãy chọn lại file.");
                if (rows.Count==0) throw new InvalidDataException("Sheet trống.");
                sources[kind]=new(src.Path,actual,options.ToArray(),rows.Count-1,modified,length);
                sheets[kind]=rows;
            } catch (Exception ex) { throw new InvalidDataException(kind+" · "+ex.Message,ex); }
        }
        return new(sources,sheets,DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss",CultureInfo.InvariantCulture));
    }
    public static void CheckUnchanged(ImportBatch batch)
    {
        foreach (var (kind,src) in batch.Sources) {
            var info=new FileInfo(src.Path);
            if (!info.Exists || info.LastWriteTimeUtc.Ticks!=src.Modified || info.Length!=src.Size)
                throw new IOException(kind+" · File vừa thay đổi hoặc không còn truy cập được. Hãy đồng bộ lại.");
        }
    }
}
