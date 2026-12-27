using System.Text.Json;

namespace Ecc.Desktop;

// Advisory only. Never reserve memory or dispatch a server from this read path.
internal static class ResourcePlanning
{
    internal sealed record Estimate(string confidence,string headline,string detail,bool warning,
        double? cpu,double? ram,HostReading? host,long samples,int hours,long lastMs);
    internal static object Read(PerformanceHistory history,string op,JsonElement input,long now)
    {
        static bool Key(string prefix)=>prefix.Length is >0 and <=32&&prefix.All(c=>char.IsAsciiLetterOrDigit(c)||c is '-' or '_');
        if(op=="History"){
            var range=input.GetProperty("range").GetString();
            var prefix=input.GetProperty("prefix").GetString();
            if(range is not ("hour" or "day" or "week" or "month")||prefix==null||prefix!=""&&!Key(prefix))
                throw new InvalidDataException();
            return history.Query(prefix,range);
        }
        var items=input.GetProperty("targets");
        if(op!="Capacity"||items.ValueKind!=JsonValueKind.Array||items.GetArrayLength() is <1 or >32)
            throw new InvalidDataException();
        var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var views=new List<HistoryView>();
        foreach(var item in items.EnumerateArray()){
            var key=item.GetProperty("prefix").GetString();
            var revision=item.GetProperty("revision").GetString();
            if(key==null||!Key(key)||!seen.Add(key)||revision is not {Length:64}||!revision.All(char.IsAsciiHexDigit))
                throw new InvalidDataException();
            views.Add(history.Query(key,"week",revision));
        }
        return Project(views,history.CurrentHost,now);
    }

    internal static Estimate Project(List<HistoryView> views,HostReading? host,long now)
    {
        // Independent observed high-water marks are intentionally conservative.
        // Never promote a partial multi-profile sum to a launch recommendation.
        double cpu=0,ram=0;
        long samples=0,last=long.MaxValue;
        int hours=int.MaxValue,continuousHours=int.MaxValue;
        bool limited=false;
        if(views.Count==0)return new("Insufficient","No profiles selected","Select a profile to estimate launch requirements.",
            false,null,null,null,0,0,0);
        foreach(var view in views){
            var observed=view.points.OfType<HistoryPoint>().Where(p=>
                p.lastMs>now-7L*86400000&&p.lastMs<=now&&p.samples>0).ToArray();
            var points=observed.Where(p=>
                p.pairedSamples>0&&p.pairedLastMs>now-7L*86400000&&p.pairedLastMs<=now&&
                p.cpu is >=0 and <=100&&p.ram is >0 and <=1e9).ToArray();
            long count=points.Sum(p=>(long)p.pairedSamples);
            if(count<10)return new("Insufficient","Insufficient profile history",
                "Each selected profile needs at least 10 paired CPU and RAM samples from its current configuration in the last seven days.",
                false,null,null,null,count,points.Length,0);
            samples+=count;
            hours=Math.Min(hours,points.Length);
            continuousHours=Math.Min(continuousHours,points.Count(p=>!p.gap&&p.pairedSamples>=60));
            last=Math.Min(last,points.Max(p=>p.pairedLastMs));
            // Once the paired evidence gate is met, retain independent valid
            // peaks even during an outage of the other counter.
            cpu+=observed.Where(p=>p.cpu is >=0 and <=100).Max(p=>p.cpu!.Value);
            ram+=observed.Where(p=>p.ram is >0 and <=1e9).Max(p=>p.ram!.Value);
            limited|=view.warning!=null||observed.Length!=points.Length;
        }
        if(host is not {cpu:>=0 and <=100,ram:>=0,ramTotal:>0}||host.ram>host.ramTotal||now-host.time is <0 or >5000)
            return new("Insufficient","Current host load unavailable","Check Performance for fresh CPU and memory readings.",
                false,cpu,ram,null,samples,hours,last);
        string confidence=limited||continuousHours<2||now-last>86400000?"Low":continuousHours<12?"Moderate":"Higher";
        double free=host.ramTotal.Value-host.ram.Value-ram,load=host.cpu.Value+cpu;
        bool memory=free<Math.Max(1,host.ramTotal.Value*.1),processor=load>=90;
        string summary=free<0?"Projected memory exceeds host capacity":
            memory&&processor?"Limited CPU and memory after launch":memory?"Limited memory after launch":
            processor?"High CPU demand after launch":"Within estimated capacity";
        string detail=FormattableString.Invariant($"Estimated host load · {load:0.#}% CPU · {ram+host.ram.Value:0.#} of {host.ramTotal.Value:0.#} GiB RAM. ")+
            (free<0?FormattableString.Invariant($"Short by {Math.Abs(free):0.#} GiB."):FormattableString.Invariant($"About {free:0.#} GiB free."))+
            (memory||processor?" Consider running fewer servers.":"");
        return new(confidence,summary,detail,memory||processor,cpu,ram,host,samples,hours,last);
    }
}
