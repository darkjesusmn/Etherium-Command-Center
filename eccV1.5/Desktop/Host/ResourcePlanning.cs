using System.Text.Json;

namespace Ecc.Desktop;

// Advisory only. Never reserve memory or dispatch a server from this read path.
internal static class ResourcePlanning
{
    private const long Day=86_400_000;
    internal sealed record ProfileEvidence(string prefix,long pairedSamples,int pairedHours,int gapHours,long lastMs,
        bool stale,bool limited,bool sufficient,double? cpu,double? ram,double? freeGiB,double? totalGiB,long diskMs);
    internal sealed record Estimate(string confidence,string headline,string detail,bool warning,
        double? cpu,double? ram,HostReading? host,long samples,int hours,long lastMs,ProfileEvidence[] profiles);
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
        if(op!="Capacity"||input.ValueKind!=JsonValueKind.Object||!input.TryGetProperty("targets",out var items)||
            items.ValueKind!=JsonValueKind.Array||items.GetArrayLength() is <1 or >32)
            throw new InvalidDataException();
        var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var views=new List<HistoryView>();
        var drives=new Dictionary<string,char>();
        foreach(var item in items.EnumerateArray()){
            if(item.ValueKind!=JsonValueKind.Object)throw new InvalidDataException();
            string? key=null,revision=null;
            char? drive=null;
            foreach(var property in item.EnumerateObject()){
                if(property.Value.ValueKind!=JsonValueKind.String)throw new InvalidDataException();
                switch(property.Name){
                    case "prefix" when key==null:key=property.Value.GetString();break;
                    case "revision" when revision==null:revision=property.Value.GetString();break;
                    case "drive" when drive==null:
                        drive=PerformanceHistory.DriveLetter(property.Value.GetString())??throw new InvalidDataException();
                        break;
                    default:throw new InvalidDataException();
                }
            }
            if(key==null||!Key(key)||!seen.Add(key)||revision is not {Length:64}||!revision.All(char.IsAsciiHexDigit))
                throw new InvalidDataException();
            if(drive is char letter)drives.Add(key,letter);
            views.Add(history.Query(key,"week",revision));
        }
        return Project(views,history.CurrentHost,now,drives);
    }

    internal static Estimate Project(List<HistoryView> views,HostReading? host,long now,
        IReadOnlyDictionary<string,char>? drives=null)
    {
        // Independent observed high-water marks are intentionally conservative.
        // Never promote a partial multi-profile sum to a launch recommendation.
        if(views.Count==0)return new("Insufficient","No profiles selected","Select a profile to estimate launch requirements.",
            false,null,null,null,0,0,0,[]);
        if(host==null||host.time<=0||now-host.time is <0 or >5000)host=null;
        var profiles=new ProfileEvidence[views.Count];
        int index=0,continuousHours=int.MaxValue;
        foreach(var view in views){
            double? cpuPeak=null,ramPeak=null;
            long count=0,lastPair=0;
            int pairedHours=0,gaps=0,continuous=0;
            bool limited=view.warning!=null;
            foreach(var p in view.points){
                // Empty hours can be a stopped server. Report gaps only in
                // observed hours, including hours without a usable pair.
                if(p==null||p.lastMs<=now-7*Day||p.lastMs>now||p.samples is <=0 or >3_600_000)continue;
                bool validCpu=p.cpu is >=0 and <=100,validRam=p.ram is >0 and <=1e9;
                if(validCpu&&(cpuPeak==null||p.cpu>cpuPeak))cpuPeak=p.cpu;
                if(validRam&&(ramPeak==null||p.ram>ramPeak))ramPeak=p.ram;
                if(!validCpu||!validRam||p.pairedSamples<=0||p.pairedSamples>p.samples||
                    p.pairedLastMs<=now-7*Day||p.pairedLastMs>p.lastMs){
                    limited=true;
                    gaps++;
                    continue;
                }
                count+=p.pairedSamples;
                pairedHours++;
                lastPair=Math.Max(lastPair,p.pairedLastMs);
                if(p.gap)gaps++;
                else if(p.pairedSamples>=60)continuous++;
            }
            continuousHours=Math.Min(continuousHours,continuous);
            VolumeReading? disk=null;
            if(drives!=null&&drives.TryGetValue(view.prefix,out var letter))
                disk=host?.Volumes?.GetValueOrDefault(letter);
            profiles[index++]=new(view.prefix,count,pairedHours,gaps,lastPair,lastPair==0||now-lastPair>Day,
                limited,count>=10,cpuPeak,ramPeak,disk?.Free,disk?.Total,
                disk?.Free!=null||disk?.Total!=null?host!.time:0);
        }
        if(host is not {cpu:>=0 and <=100,ram:>=0 and <=1e9,ramTotal:>0 and <=1e9}||host.ram>host.ramTotal)host=null;
        long samples=profiles.Sum(p=>p.pairedSamples),last=profiles.Min(p=>p.lastMs);
        int hours=profiles.Min(p=>p.pairedHours);
        if(profiles.Any(p=>!p.sufficient))return new("Insufficient","Insufficient profile history",
            "Each selected profile needs at least 10 paired CPU and RAM samples from its current configuration in the last seven days.",
            false,null,null,host,samples,hours,last,profiles);
        double cpu=profiles.Sum(p=>p.cpu!.Value),ram=profiles.Sum(p=>p.ram!.Value);
        if(host is not {cpu:double currentCpu,ram:double used,ramTotal:double capacity})
            return new("Insufficient","Current host load unavailable","Check Performance for fresh CPU and memory readings.",
                false,cpu,ram,null,samples,hours,last,profiles);
        string confidence=continuousHours<2||profiles.Any(p=>p.limited||p.stale)?"Low":continuousHours<12?"Moderate":"Higher";
        // Preserve equality at the decimal warning boundary (e.g. 32 - 24.8 - 4 = 3.2 GiB).
        decimal free=(decimal)capacity-(decimal)used-(decimal)ram;
        double load=currentCpu+cpu;
        bool memory=free<Math.Max(1m,(decimal)capacity*.1m),processor=load>=90;
        bool fullDrive=profiles.Any(p=>p.freeGiB==0);
        string summary=free<0?"Projected memory exceeds host capacity":
            fullDrive?"A selected game drive is full":
            memory&&processor?"Limited CPU and memory after launch":memory?"Limited memory after launch":
            processor?"High CPU demand after launch":"Within estimated capacity";
        string detail=FormattableString.Invariant($"Estimated host load · {load:0.#}% CPU · {ram+used:0.#} of {capacity:0.#} GiB RAM. ")+
            (free<0?FormattableString.Invariant($"Short by {Math.Abs(free):0.#} GiB."):FormattableString.Invariant($"About {free:0.#} GiB free."))+
            (memory||processor?" Consider running fewer servers.":"")+
            (fullDrive?" A selected game drive has no free space. Check storage before launching.":"");
        return new(confidence,summary,detail,memory||processor||fullDrive,cpu,ram,host,samples,hours,last,profiles);
    }
}
