using Microsoft.Data.Sqlite;
using System.Text.Json;

namespace RequestSummary;

sealed class ReportStore(string directory, LocalData account)
{
    public string Location => Path.Combine(directory,"RequestSummary.db");
    SqliteConnection Open(bool write)
    {
        var builder=new SqliteConnectionStringBuilder {
            DataSource=Location, Pooling=false,
            Mode=write ? SqliteOpenMode.ReadWriteCreate : SqliteOpenMode.ReadOnly
        };
        var connection=new SqliteConnection(builder.ConnectionString);
        connection.Open();
        return connection;
    }
    // Only these constant table/column names can enter SQL. Excel values use parameters.
    static readonly Dictionary<string,string> Fields=new() {
        ["PO"]="po_no TEXT,item TEXT,sap TEXT,description TEXT,po_date TEXT,unit TEXT,ordered REAL,received REAL,remaining REAL,status TEXT",
        ["GR"]="po_no TEXT,item TEXT,sap TEXT,movement TEXT,quantity REAL,unit TEXT,posting_date TEXT,document TEXT,document_item TEXT",
        ["Request"]="po_no TEXT,sap TEXT,description TEXT,requested_date TEXT,requested REAL,unit TEXT,ordered REAL,received REAL,status TEXT,match_status TEXT"
    };
    public HashSet<(string,string)> Prior(){
        account.RequireAdmin();
        var result=new HashSet<(string,string)>();
        if(!File.Exists(Location))return result;
        using var db=Open(false);
        using var cmd=db.CreateCommand();
        cmd.CommandText="SELECT count(*) FROM sqlite_master WHERE type='table' AND name='pr_used'";
        if(Convert.ToInt32(cmd.ExecuteScalar())==0)return result;
        cmd.CommandText="SELECT sap,pr FROM pr_used";
        using var reader=cmd.ExecuteReader();
        while(reader.Read())result.Add((reader.GetString(0),reader.GetString(1)));
        return result;
    }
    public Dictionary<string,Source> Sources()
    {
        account.RequireAdmin();
        var legacy=account.LegacyPath;
        var sources=ExcelSources.Kinds.ToDictionary(k=>k,k=>new Source(legacy,legacy==""?"":k,legacy==""?Array.Empty<string>():new[]{k}));
        if (!File.Exists(Location)) return sources;
        using var db=Open(false);
        using var cmd=db.CreateCommand();
        cmd.CommandText="PRAGMA user_version";
        if (Convert.ToInt32(cmd.ExecuteScalar())==0) return sources;
        cmd.CommandText="SELECT count(*) FROM sqlite_master WHERE type='table' AND name='pr_config'";
        if(Convert.ToInt32(cmd.ExecuteScalar())!=0){
            cmd.CommandText="SELECT source FROM pr_config LIMIT 1";
            if(cmd.ExecuteScalar() is string json)sources["ME56"]=JsonSerializer.Deserialize<Source>(json)!;
        }
        cmd.CommandText="SELECT kind,origin FROM sources";
        using var reader=cmd.ExecuteReader();
        while(reader.Read()) sources[reader.GetString(0)]=JsonSerializer.Deserialize<Source>(reader.GetString(1))!;
        return sources;
    }
    public void Save(ImportBatch batch,JsonElement mapping)
    {
        account.RequireAdmin();
        ExcelSources.CheckUnchanged(batch);
        using var db=Open(true);
        using var tx=db.BeginTransaction();
        using var cmd=db.CreateCommand();
        cmd.Transaction=tx;
        cmd.CommandText="PRAGMA user_version";
        if(Convert.ToInt32(cmd.ExecuteScalar())>1)throw new InvalidDataException("Cần bản ứng dụng mới hơn để cập nhật dữ liệu.");
        cmd.CommandText="""
          CREATE TABLE IF NOT EXISTS sources(kind TEXT PRIMARY KEY,origin TEXT NOT NULL,header TEXT NOT NULL,updated TEXT NOT NULL);
          DELETE FROM sources;
          PRAGMA user_version=1;
          """;
        cmd.ExecuteNonQuery();
        foreach(var (kind,fields) in Fields) {
            var rows=batch.Sheets[kind];
            var mapped=mapping.GetProperty(kind);
            if(mapped.GetArrayLength()!=rows.Count-1)throw new InvalidDataException(kind+" · Số dòng sau đối chiếu không khớp.");
            cmd.Parameters.Clear();
            cmd.CommandText=$"CREATE TABLE IF NOT EXISTS {kind}(row_id INTEGER PRIMARY KEY,raw_json TEXT NOT NULL,{fields}); DELETE FROM {kind};";
            cmd.ExecuteNonQuery();
            cmd.CommandText="INSERT INTO sources VALUES($kind,$source,$header,$updated)";
            cmd.Parameters.AddWithValue("$kind",kind);
            cmd.Parameters.AddWithValue("$source",JsonSerializer.Serialize(batch.Sources[kind]));
            cmd.Parameters.AddWithValue("$header",JsonSerializer.Serialize(rows[0]));
            cmd.Parameters.AddWithValue("$updated",batch.Updated);
            cmd.ExecuteNonQuery();
            cmd.Parameters.Clear();
            var types=fields.Split(',');
            cmd.CommandText=$"INSERT INTO {kind} VALUES($row,$raw,"+string.Join(",",types.Select((_,i)=>"$v"+i))+")";
            var row=cmd.Parameters.Add("$row",SqliteType.Integer);
            var raw=cmd.Parameters.Add("$raw",SqliteType.Text);
            var values=types.Select((t,i)=>cmd.Parameters.Add("$v"+i,t.EndsWith(" REAL")?SqliteType.Real:SqliteType.Text)).ToArray();
            cmd.Prepare();
            int index=0;
            foreach(var item in mapped.EnumerateArray()) {
                if(item.GetArrayLength()!=values.Length) throw new InvalidDataException(kind+" · Thiếu trường sau đối chiếu.");
                row.Value=++index;
                raw.Value=JsonSerializer.Serialize(rows[index]);
                int i=0;
                foreach(var field in item.EnumerateArray()) {
                    values[i++].Value=field.ValueKind switch {
                        JsonValueKind.Null=>DBNull.Value,
                        JsonValueKind.Number=>field.GetDouble(),
                        JsonValueKind.String=>field.GetString()!,
                        _=>throw new InvalidDataException("Dữ liệu đối chiếu không hợp lệ.")
                    };
                }
                cmd.ExecuteNonQuery();
            }
        }
        cmd.Parameters.Clear();
        cmd.CommandText="""
          CREATE INDEX IF NOT EXISTS po_match ON PO(po_no,sap,item);
          CREATE INDEX IF NOT EXISTS gr_match ON GR(po_no,item,sap);
          CREATE INDEX IF NOT EXISTS request_match ON Request(po_no,sap);
          """;
        cmd.ExecuteNonQuery();
        Me56.Save(cmd,batch);
        ExcelSources.CheckUnchanged(batch);
        tx.Commit();
    }
    public object Read()
    {
        if(!account.SignedIn)throw new UnauthorizedAccessException();
        if(!File.Exists(Location))throw new InvalidOperationException("Chưa có dữ liệu. Quản trị viên cần mở Nguồn dữ liệu để đồng bộ lần đầu.");
        using var db=Open(false);
        using var tx=db.BeginTransaction(deferred:true);
        using var cmd=db.CreateCommand();
        cmd.Transaction=tx;
        var sheets=new Dictionary<string,List<JsonElement>>();
        string updated="";
        cmd.CommandText="SELECT kind,header,updated FROM sources";
        using(var reader=cmd.ExecuteReader()) {
            while(reader.Read()) {
                sheets[reader.GetString(0)]=[JsonSerializer.Deserialize<JsonElement>(reader.GetString(1))];
                updated=reader.GetString(2);
            }
        }
        foreach(var kind in Fields.Keys) {
            if(!sheets.TryGetValue(kind,out var rows))throw new InvalidDataException("Thiếu nguồn "+kind+" trong cơ sở dữ liệu.");
            cmd.CommandText=$"SELECT raw_json FROM {kind} ORDER BY row_id";
            using var reader=cmd.ExecuteReader();
            while(reader.Read()) rows.Add(JsonSerializer.Deserialize<JsonElement>(reader.GetString(0)));
        }
        tx.Commit();
        return new { name="RequestSummary.db",updated,sheets };
    }
}
