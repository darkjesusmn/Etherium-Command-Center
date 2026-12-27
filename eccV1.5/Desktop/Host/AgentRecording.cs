using System.Text.Json;

namespace Ecc.Desktop;

// Desktop-only replay. Neither a path nor an offset ever comes from the view.
internal static class AgentRecording
{
    internal sealed record Cursor(string Ticket,string[] Segments,int Index,long End,DiagnosticExports.Identity? Identity);
    internal sealed record Frame(DateTime utc,double? cpu,double? ram,double? read,double? write);
    internal static (Frame[] Frames,Cursor? Next) Read(string root,string prefix,Cursor? cursor,CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        string dir=Path.Combine(root,"Logs","Desktop","Recordings");
        string leasePath=Path.Combine(dir,".ecc-recording.lock");
        DiagnosticExports.Check(leasePath);
        using var lease=new FileStream(leasePath,FileMode.Open,FileAccess.Read,FileShare.None);
        DiagnosticExports.Verify(lease.SafeFileHandle,leasePath);
        if(cursor==null){
            var segments=new List<string>();
            int count=0;
            foreach(string file in Directory.EnumerateFiles(dir)){
                token.ThrowIfCancellationRequested();
                if(++count>4096)throw new IOException();
                if(DiagnosticExports.Segment.IsMatch(Path.GetFileName(file)))segments.Add(file);
            }
            if(segments.Count==0)return ([],null);
            segments.Sort(StringComparer.Ordinal);
            cursor=new("",segments.ToArray(),segments.Count-1,0,null);
        }
        string path=cursor.Segments[cursor.Index];
        DiagnosticExports.Check(path);
        using var input=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read);
        var identity=DiagnosticExports.Verify(input.SafeFileHandle,path);
        if(identity.Bytes>32L*1024*1024||cursor.Identity!=null&&identity!=cursor.Identity)throw new IOException();
        long end=cursor.Identity==null?identity.Bytes:cursor.End;
        int length=(int)Math.Min(end,2097152);
        long start=end-length;
        input.Position=start;
        byte[] buffer=new byte[length];
        input.ReadExactly(buffer);
        var frames=new List<Frame>(10);
        string key="profile."+prefix+".";
        int pos=length;
        if(pos>0&&buffer[pos-1]!=10)throw new JsonException();
        while(pos>0&&frames.Count<10){
            token.ThrowIfCancellationRequested();
            int offset=buffer.AsSpan(0,pos-1).LastIndexOf((byte)10)+1;
            if(offset==0&&start!=0)break;
            if(pos-offset>1048576)throw new JsonException();
            using var doc=JsonDocument.Parse(buffer.AsMemory(offset,pos-offset),
                new JsonDocumentOptions{AllowDuplicateProperties=false,MaxDepth=24});
            var row=doc.RootElement;
            if(row.ValueKind!=JsonValueKind.Object||!row.TryGetProperty("utc",out var stamp)||
               stamp.ValueKind!=JsonValueKind.String||!stamp.TryGetDateTime(out var utc)||utc.Kind!=DateTimeKind.Utc)
                throw new JsonException();
            double? Metric(string field,double limit)=>row.TryGetProperty(field,out var v)&&
                v.ValueKind==JsonValueKind.Number&&v.TryGetDouble(out double n)&&n>=0&&n<=limit?Math.Round(n,2):null;
            bool valid=Metric(key+"Valid",1)==1;
            frames.Add(new(utc,Metric("cpu",100),Metric("ram",1048576),
                valid?Metric(key+"read",1048576):null,valid?Metric(key+"write",1048576):null));
            pos=offset;
        }
        if(length>0&&pos==length||identity!=DiagnosticExports.Verify(input.SafeFileHandle,path))throw new IOException();
        string ticket=Guid.NewGuid().ToString("N");
        Cursor? next=start+pos>0?new(ticket,cursor.Segments,cursor.Index,start+pos,identity):
            cursor.Index>0?new(ticket,cursor.Segments,cursor.Index-1,0,null):null;
        return (frames.ToArray(),next);
    }
}
